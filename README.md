# Receivables Ageing & Collections for SMEs

A small pipeline that generates a fake invoice and payment ledger, validates it, measures how
late customers really pay (DSO, ageing, collection effectiveness), profiles each customer's
payment behaviour, and produces a prioritized "call these first" list — writing the input data
and the results into a single Excel workbook.

The question it answers: **why is the cash from your sales arriving so late, and who should you
chase first?** It is the other half of working capital: the inventory posts covered cash tied up in
stock; this covers cash tied up in unpaid invoices.

- **DSO** (days sales outstanding) — `open receivables / credit sales in the last 90 days × 90`, tracked every 30 days.
- **Best-possible DSO** — the same, but counting only receivables *not yet due*. The gap between the two is
  the number of days of sales trapped by lateness.
- **Ageing** — open invoices grouped into *not yet due, 1–30, 31–60, 61–90, over 90* days past due.
- **Collection effectiveness index (CEI)** — `(opening receivables + credit sales − closing receivables) /
  (opening receivables + credit sales − closing current receivables) × 100` over the last 90 days.
- **Customer payment profiles** — average days to pay, average days late, share of invoices paid late, spread,
  and the financing cost of the lateness (`amount × annual rate × days late / 365`); each customer is classed
  *Reliable*, *Slow* or *Chronic*.
- **Dunning list** — every overdue invoice ranked by `amount × (1 + days overdue / 30)`, with the cumulative share of
  overdue cash (so you can see how few calls recover half of it), an assumed collection probability by bucket and a
  suggested action (reminder email, phone call, escalate).

> The financing rate and the collection probabilities per bucket are assumptions you should replace with your own.

## How it works

Three scripts, run in order, each consuming the previous one's output:

1. **`generate_data.py`** — uses [Faker](https://faker.readthedocs.io/) to create about two years of invoices
   for ~30 customers with different payment habits (most reliable, some slow, a few chronic late payers whose
   invoices sometimes stay open for good), as of a fixed ledger date, and writes `data/invoices_raw.csv`.
   A small percentage of rows are deliberately corrupted (negative amounts, due dates before invoice dates,
   payments before invoicing, bad dates, blanks, a duplicate ID) so the next step has real errors to catch.
2. **`validate_data.py`** — checks every row against the schema in `receivables_common.py` (via
   [pydantic](https://docs.pydantic.dev/)), drops invalid or duplicate rows, and writes:
   - `data/invoices_validated.csv` — the clean rows
   - `data/validation_report.txt` — what was rejected and why
3. **`analyze_receivables.py`** — reads `data/invoices_validated.csv` and writes `output/receivables_analysis.xlsx` with six sheets:
   - **Input Data** — the validated records the analysis ran on
   - **Summary** — DSO, best-possible DSO, CEI, overdue cash, cost of lateness, how many calls recover half the overdue cash
   - **DSO Trend** — DSO vs. best-possible DSO every 30 days (with a chart)
   - **Ageing** — open invoices by days past due (with a chart)
   - **Customer Profiles** — payment behaviour per customer (chronic payers highlighted)
   - **Dunning List** — overdue invoices in priority order with the suggested action

`receivables_common.py` holds the shared data model, the ledger date and file paths used by all three scripts.

> **Example results:** the generated data and workbook (seed 42) are committed in [`data/`](./data) and [`output/`](./output).

## Setup

### 1. Get the code

```powershell
git clone <your-repo-url>
cd receivables-collection-for-smes
```

### 2. Create and activate a virtual environment

**Windows (PowerShell):**

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
```

**macOS / Linux:**

```bash
python3 -m venv .venv
source .venv/bin/activate
```

### 3. Install dependencies

```powershell
pip install -r requirements.txt
```

Requires Python 3.10+ (PEP 604 type hints; no `scipy` or `numpy` needed).

## Usage

Run the three scripts in order from the project root, with the virtual environment activated:

```powershell
python generate_data.py --customers 30 --months 24 --error-rate 0.03 --seed 42
python validate_data.py
python analyze_receivables.py
```

Then open `output/receivables_analysis.xlsx`.

### Options

| Script | Flag | Default | Description |
| --- | --- | --- | --- |
| `generate_data.py` | `--customers` | `30` | Number of customers |
| | `--months` | `24` | Months of invoice history |
| | `--as-of` | `2026-11-30` | Ledger date (open invoices are measured at this date) |
| | `--error-rate` | `0.03` | Fraction of rows to deliberately corrupt (`0` for a clean dataset) |
| | `--seed` | none | Random seed, for reproducible output |
| | `--output` | `data/invoices_raw.csv` | Where to write the raw data |
| `validate_data.py` | `--input` | `data/invoices_raw.csv` | File to validate |
| | `--output` | `data/invoices_validated.csv` | Where to write the cleaned data |
| | `--report` | `data/validation_report.txt` | Where to write the rejection report |
| `analyze_receivables.py` | `--input` | `data/invoices_validated.csv` | File to analyze |
| | `--output` | `output/receivables_analysis.xlsx` | Where to write the results workbook |
| | `--as-of` | `2026-11-30` | Measurement date (use the same as the ledger) |
| | `--financing-rate` | `0.09` | Annual cost of financing receivables |
| | `--dso-window-days` | `90` | Sales window used for DSO and CEI |

You can drop in your own invoice export (columns in `receivables_common.py`, blank `paid_date` for open
invoices) and run it straight through `validate_data.py` and `analyze_receivables.py`, skipping `generate_data.py`.

## Project layout

```
receivables-collection-for-smes/
├── receivables_common.py    # shared schema, ledger date + file paths
├── generate_data.py         # step 1: fake data generation
├── validate_data.py         # step 2: schema validation / cleaning
├── analyze_receivables.py   # step 3: DSO, ageing, profiles, dunning list -> Excel
├── requirements.txt
├── data/                    # synthetic CSVs + validation report (committed)
└── output/                  # Excel workbook (committed)
```

Unlike some sibling demos, `data/` and `output/` are **committed** so you can open the synthetic inputs
and the results without running anything. Only `.venv/`, caches and editor files are gitignored.

> **Disclaimer** — This software is provided for educational and demonstration purposes only. See the full [Disclaimer & EULA](./DISCLAIMER.md) for details.

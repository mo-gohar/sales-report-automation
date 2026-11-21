# Sales Report Automation

**Turn a folder of messy monthly sales files into one clean, formatted Excel report — in one command.**

![Generated Excel report: KPIs, monthly trend and revenue chart](docs/report.webp)

Many small businesses spend hours every month copying sales exports into one sheet, fixing typos, deleting duplicates and rebuilding the same charts. This tool does all of it automatically in a few seconds.

```
data/raw/                                    reports/
├── sales_2026_01.xlsx                       └── sales_report.xlsx
├── sales_2026_02.xlsx      ──────────▶          ├── Summary (KPIs + trend chart)
├── sales_2026_03.xlsx    python sales_report.py ├── By Product / Region / Channel
├── sales_2026_04.csv                            ├── Top Customers
├── sales_2026_05.xlsx                           ├── Clean Data (filterable)
└── sales_2026_06.xlsx                           └── Data Quality (audit log)
```

## What it handles automatically

| Problem in the raw files | What the tool does |
|---|---|
| Column names differ each month (`Qty`, `Quantity`, `units`) | Matches them to one standard layout |
| Excel **and** CSV files mixed together | Reads both |
| `"  wireless mouse"`, `"WIRELESS MOUSE"` | Unifies to `Wireless Mouse` (keeps brand spelling like `USB-C Hub`) |
| Prices typed as text: `"1,250.00 EGP"` | Converts to numbers |
| Same order exported twice | Removes the duplicate |
| Missing price | Fills with that product's median price and **flags** the row |
| Missing quantity or date | Excludes the row and **lists it** for review |

Nothing is changed silently — every fix and every excluded row is recorded in the **Data Quality** sheet, so the numbers can always be traced back.

## The report

- **Summary** — Total revenue, orders, units, average order value, active customers, a month-by-month table with growth %, and a revenue trend chart
- **By Product / By Region / By Channel** — revenue, units, orders and share of total, each with a chart
- **Top Customers** — best customers by revenue, with their last order date
- **Clean Data** — the full merged dataset with filters and frozen headers, ready for pivot tables
- **Data Quality** — audit log of every fix and every excluded row

Charts are native Excel charts (not images), totals are live `SUM` formulas, and every sheet is set up to print one page wide.

## Quick start

```bash
pip install -r requirements.txt

# 1. (optional) create demo data with realistic problems
python generate_sample_data.py

# 2. build the report
python sales_report.py --input data/raw --output reports/sales_report.xlsx
```

### Options

| Flag | Default | Description |
|---|---|---|
| `--input` | `data/raw` | Folder containing the monthly files |
| `--output` | `reports/sales_report.xlsx` | Where to save the report |
| `--currency` | `EGP` | Currency label (`USD`, `SAR`, `EUR`, …) |
| `--top` | `10` | Number of top customers to list |

## Adapting it to a new client

Each company names its columns differently. Add their header names to `COLUMN_ALIASES` at the top of `sales_report.py`:

```python
"qty": ["qty", "quantity", "units", "unitssold", "pcs", "cantidad"],
```

Headers are matched case-insensitively and ignoring spaces and symbols, so `"Units Sold"`, `"units_sold"` and `"UNITS-SOLD"` all match `unitssold`.

## Tech

Python 3.10+ · pandas · openpyxl

## Author

Mohamed Gohar — Python automation, Excel reporting and dashboards.

More projects: [mo-gohar.github.io](https://mo-gohar.github.io)

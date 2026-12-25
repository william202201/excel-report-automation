[中文](README.md) | **English**

# Excel Report Automation

Consolidates 12 heterogeneous sales Excel workbooks into a single traceable reporting package—generating cleaned line items, pivot summaries, native Excel charts, and an itemized issue audit log in one command.

[![CI](https://github.com/william202201/excel-report-automation/actions/workflows/ci.yml/badge.svg)](https://github.com/william202201/excel-report-automation/actions/workflows/ci.yml)
![Python](https://img.shields.io/badge/Python-3.11%2B-3776AB)
![License](https://img.shields.io/badge/license-MIT-green)

*Personal portfolio project created in October 2026 using synthetic data to demonstrate Python automation, data cleaning, business reporting, and automated testing.*

![Dashboard Preview](docs/dashboard.png)

## Quick Start

Requires Python 3.11+. Microsoft Excel is **not** required.

```bash
git clone https://github.com/william202201/excel-report-automation.git
cd excel-report-automation
python -m venv .venv
# macOS / Linux
source .venv/bin/activate
# Windows PowerShell: .venv\Scripts\Activate.ps1
python -m pip install -e .
python -m excel_report demo
# Or use the installed console script:
# excel-report demo
```

Open `outputs/demo/dashboard.html` for an offline preview, or inspect `outputs/demo/report.xlsx`.

Run on your own workbooks:

```bash
python -m excel_report run --input ./my_exports --output ./outputs/my_report
python -m excel_report run --input ./my_exports --schema ./my_schema.json
```

The output directory must differ from the input directory. Only top-level `.xlsx` files in the input directory are scanned (Excel temporary `~$` files are skipped), and source files are never modified.

## Outputs

| File | Description |
| --- | --- |
| `report.xlsx` | 7 worksheets: Overview, Cleaned Details, Monthly Summary, Regional Summary, Region × Product Pivot Summary, Issue Log, and Source Audit |
| `issues.csv` | Row-level audit log with filename, sheet name, Excel row number, order ID, action taken, and failure reason |
| `dashboard.html` | Self-contained offline HTML dashboard with monthly charts (no server or external CDN required) |
| `summary.json` | Machine-readable counts (raw, accepted, quarantined, duplicate rows) and total sales for automated verification |

The sample dataset exercises 4 bilingual column-naming schemes, varying column orders, 0–2 header notes rows, non-data cover sheets, 3 date formats, string-formatted currencies, and region aliases. Across 12 workbooks (**6,024 raw rows**), the pipeline accepts **5,916 rows**, quarantines **96 rows**, and removes **12 exact duplicates**, finishing in a median of **6.4998 seconds** over 5 runs (Python 3.12.14 / Apple Silicon / macOS). See [docs/benchmark.json](docs/benchmark.json) for full records.

## Data Cleaning & Reconciliation Rules

1. **Header Detection:** Scans the first 20 rows of each sheet to locate a complete header matching the schema; duplicate column mappings raise an error. If a workbook has no recognizable data sheet, the run fails cleanly. Unmatched sheets are treated as informational notes and skipped.
2. **Strict Validation:** Rows with missing required fields, invalid dates, unknown regions, non-positive-integer quantities, non-finite amounts, out-of-range values, or invalid price precision are quarantined. Configurable upper bounds default to `100,000` for quantity and `1,000,000 CNY` for unit price. Dates accept only Excel date objects or explicit ISO/YMD formats (no ambiguous US/EU guessing).
3. **Exact Monetary Arithmetic:** Line calculations use `Decimal` and aggregations sum integer cents. Rows whose reported sales amount differs from `quantity × unit_price` by more than `0.01 CNY` are quarantined; missing sales amounts are computed automatically, and validated records always standardize on the computed value.
4. **Global Deduplication & Conflict Detection:** Valid rows are deduplicated globally by `order_id`: identical duplicates keep the first occurrence, while conflicting records with the same `order_id` quarantine *all* valid rows for that order. Assumes one row per order (multi-line orders should use a composite `order_id + line_no` key).
5. **Strict Row Reconciliation:** Every run enforces **`raw_rows = accepted_rows + quarantined_rows + duplicate_rows`** (completely blank rows are excluded), preserving exact source coordinates for every cleaned and quarantined record.

Field aliases and bounds are defined in [`excel_report/schema.json`](excel_report/schema.json). Amounts are denominated in CNY; currency conversion, returns, tax rules, and multi-currency consolidation are out of scope.

## Summaries, Charts & Safety

Monthly, regional, and Region × Product summaries are computed with `pandas` (`groupby` / `pivot_table`) and written to Excel along with two native `openpyxl` charts. **Pivot sheets are static computed tables rather than interactive Excel PivotTables**; re-run the CLI to refresh after editing source workbooks. All monetary values are precomputed at generation time without relying on Excel formula recalculation.

Text cells are written as strings in XLSX, and CSV fields escape dangerous spreadsheet formula prefixes (`=`, `+`, `-`, `@`). Input formulas are not evaluated and formula-based amounts are flagged as anomalies. Outputs are staged in a temporary directory and replaced file-by-file (not an atomic cross-file transaction); always verify exit code `0` before consuming outputs.

## Reproducible Benchmark & Tests

```bash
python -m excel_report benchmark --repeat 5
python -m unittest discover -s tests -v
```

Benchmark timing measures reading, cleaning, aggregation, and writing XLSX/CSV/HTML/JSON in-process (excluding Python startup, imports, and fixture generation). Timings vary by hardware.

## Project Structure

```text
excel_report/demo.py       Deterministic 12-workbook sample generator
excel_report/pipeline.py   Header matching, validation, deduplication, and row reconciliation
excel_report/report.py     Aggregations, native Excel charts, CSV, and HTML outputs
excel_report/cli.py        CLI entry point (`python -m excel_report` / `excel-report`) and benchmark
excel_report/schema.json   Default bilingual column aliases, region mappings, and bounds
examples/input/            Ready-to-run raw sample workbooks
examples/output/           Pre-generated output artifacts for direct inspection on GitHub
tests/                     14 unit tests covering cleaning, conflicts, decimals, outputs, and injection defense
docs/walkthrough.md        Walkthrough steps and design trade-offs
```

GitHub Actions runs all 14 tests and the full demo pipeline on Python 3.11 and 3.13, uploading generated report artifacts. Workbook reading streams rows, while accepted records and DataFrames remain in memory (very large datasets have not been stress-tested).

See [docs/walkthrough.md](docs/walkthrough.md) for walkthrough notes and design decisions. Licensed under the MIT License.

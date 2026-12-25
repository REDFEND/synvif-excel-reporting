# Excel Reporting | Two SQLite databases to an auditable workbook

**SYNVIF Studio portfolio demonstration** · Python · pandas · SQLite · XlsxWriter

Automates recurring retail reports from two separate data sources. Validates data, quarantines invalid rows, reconciles monetary totals and generates a new eight-sheet Excel workbook with three native charts. It reads source databases without modifying them and preserves the previous report if a refresh fails.

![Report preview derived from generated workbook data](evidence/DEMO.png)

## Run the demo

Python 3.13 was used for the Windows verification. In a clean checkout, create an isolated environment, install the pinned dependencies and run the tools:

```bash
python -m venv .venv
# Windows: .venv\Scripts\activate
# macOS/Linux: source .venv/bin/activate
python -m pip install -r requirements.txt
python -B run_demo.py
python -B test_workflow.py
```

Generate or refresh an Excel workbook from the included synthetic SQLite fixtures:

```bash
python -B report.py --config sample-baseline/config.json --output my_report.xlsx --log my_first_run.log
python -B report.py --config sample-refreshed/config.json --output my_report.xlsx --replace --log my_refresh.log
```

Each demo run produces new isolated test fixtures. Each refresh uses a new log filename. Real source schemas and credentials are not included.

## Verified result

| Metric | Baseline | Refreshed |
| --- | ---: | ---: |
| Net revenue (EUR) | 410 | 585 |
| Cost of goods sold (EUR) | 200 | 306 |
| Gross profit (EUR) | 210 | 279 |
| Accepted order lines | 7 | 9 |
| Reconciliation | PASS | PASS |

- Open the actual generated [baseline workbook](evidence/baseline.xlsx) and [refreshed workbook](evidence/refreshed.xlsx). Both contain eight worksheets and three native Excel charts, verified with openpyxl and OOXML checks.
- Windows test suite: **18/18 tests passed again on the clean publication copy**. [Latest test-run evidence](evidence/test-run.json) · [Verified workbook data and hashes](evidence/demo-results.json). A deliberate failed refresh left the previous workbook byte-identical. Two input database files remained byte-identical during each reporting run.
- The preview image is derived from generated workbook data, not a screenshot of native Excel.

## Implementation

`report.py` is the CLI entry point; `etl.py` validates, normalizes, deduplicates and reconciles the sources; `workbook.py` writes the report. `fixture_builder.py` and `run_demo.py` create independent synthetic data and exercise baseline, refresh and failure. `test_workflow.py` runs the automated test suite.

Validation reads SQLite using read-only connections; currency math uses integer cents. Workbook includes Dashboard, Monthly, Stores, Categories, Transactions, Targets, Rejects and Audit. Generated reports are reopened and checked before atomic publication. Existing non-report files are not overwritten.

## Boundaries

Independent AI-assisted portfolio demo using synthetic data, not a paid client delivery. No real credentials, customer records, external database engine, client template or financial advice. Native Excel GUI was not tested. PostgreSQL/MySQL/SQL Server integration and production data contracts require adaptation and separate testing. Two separate SQLite inputs do not share an atomic snapshot; coordinated upstream snapshots are required for live production use.

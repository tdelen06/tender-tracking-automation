# Tender Tracking Automation

Collect local feeds, reconcile tender revisions in SQLite and export Excel deadline reports.

**Independent reconstruction · Synthetic data · Python 3.11+ · SQLite · openpyxl**

![Formatted output from the sample run](run.png)

## Architecture

```mermaid
flowchart TD
A[Local CSV snapshots] --> B[Normalize references] --> C[(SQLite revision index)] --> D[Deadline rules]
D --> E[Excel workbook]
D --> F[CSV export]
```

## Quick start

From a fresh clone, run these commands in the repository root with Python 3.11 or later in a virtual environment.

```sh
python -m pip install -r requirements.txt
python demo.py
python -m unittest -v
```

## Problem and workflow

Repeated bulletins can hide a changed specification. The demo reduces five feed rows to three notices while retaining the newest document reference.

**Flow** — Python reads two CSV snapshots, trims and uppercases each reference, then indexes notices in SQLite. A higher revision replaces the previous record. Equal revisions keep the first row. An invalid date rolls back the import. The export sorts by deadline and reference.

Change T-102 in [feed B](feeds/b.csv) to revision 3 with a new document ID and rerun. Inspect `report.csv` and `deadlines.xlsx`. The workbook highlights urgent notices and missing specifications. Each run automatically scans `feeds/*.csv` and updates `notices.sqlite`. An unchanged second run skips all five rows. The fixed reporting date is 1 May 2030. Deadlines zero to three days away are urgent. Blank document IDs become **MISSING**.

Use a fresh directory to reset the sample. Use trusted synthetic inputs only. Local files simulate collection. This demo neither contacts procurement portals nor downloads documents.

## Scope and verification

The source systems are simulated by local snapshots. SQLite and XLSX generation run locally. Only document references are tracked.

**4 tests passed** on Windows with Python 3.13. Replay, reversed feed order, transaction rollback, SQLite persistence and workbook readback are covered by [the automated tests](test_demo.py). These results apply only to the demo.

[Explore the engineering portfolio](https://github.com/tdelen06) · [Next project](https://github.com/tdelen06/tender-quotation-management)

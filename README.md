# Automated Excel Reporting Pipeline (`pandas` + `openpyxl` + GitHub Actions)

Clean, modular Python reporting pipeline that ingests multi-file `.csv` / `.xlsx` batches, normalizes mixed dates & blank values, removes duplicates, and generates a formatted **Master Excel Report (`master_report.xlsx`)** complete with a **Pivot-style Summary sheet, embedded BarChart, styled headers, auto-fitted column widths, and autofilters**.

## Repository Structure

```text
├── .github/workflows/excel_report.yml  # Runs pytest on push + daily cron & manual trigger + artifact upload
├── Dockerfile                          # Optional container runner
├── data/input/                         # Sample multi-file CSV/Excel inputs
├── src/report_pipeline.py              # Modular ingestion, cleaning, summary & openpyxl formatting
└── tests/test_report_pipeline.py       # Unit & end-to-end pytest suite
```

## Quick Start

```bash
pip install -r requirements.txt
pytest -v
python -m src.report_pipeline --input-dir data/input --output output/master_report.xlsx
```

## GitHub Actions Automation
- **Every Push / PR**: Executes `pytest -v` to guarantee zero regressions.
- **Daily Schedule (`0 6 * * *`) & Manual `workflow_dispatch`**: Runs the full Excel report pipeline and uploads `master-excel-report` (`output/master_report.xlsx`) directly as a downloadable workflow artifact.

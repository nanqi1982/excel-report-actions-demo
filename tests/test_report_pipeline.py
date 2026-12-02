from __future__ import annotations

from pathlib import Path

import openpyxl
import pandas as pd
import pytest

from src.report_pipeline import build_summary, clean_records, load_input_files, run_pipeline


def test_clean_records_dedup_dates_and_blanks() -> None:
    raw = pd.DataFrame([
        {"date": "2026/11/01", "region": " North ", "category": "Cloud", "salesperson": "Alice", "units": "10", "revenue": "1500.5"},
        # Exact duplicate with different date string representation
        {"date": "2026-11-01", "region": "North", "category": "Cloud", "salesperson": "Alice", "units": 10, "revenue": 1500.50},
        # Blank category, blank units, US-style date
        {"date": "11-05-2026", "region": "", "category": None, "salesperson": "Bob", "units": None, "revenue": "420"},
        # Corrupt date row -> dropped safely
        {"date": "not-a-date", "region": "West", "category": "AI", "salesperson": "Eve", "units": 2, "revenue": 99},
    ])

    cleaned = clean_records(raw)
    assert len(cleaned) == 2
    assert list(cleaned["date"]) == ["2026-11-01", "2026-11-05"]
    row_bob = cleaned.iloc[1]
    assert row_bob["region"] == "Unassigned"
    assert row_bob["category"] == "Uncategorized"
    assert row_bob["units"] == 0
    assert row_bob["revenue"] == pytest.approx(420.0)


def test_end_to_end_pipeline_creates_formatted_workbook_and_chart(tmp_path: Path) -> None:
    in_dir = tmp_path / "input"
    in_dir.mkdir()

    pd.DataFrame([
        {"date": "2026-11-01", "region": "US", "category": "Analytics", "salesperson": "Mia", "units": 5, "revenue": 1250.0},
        {"date": "2026/11/02", "region": "EU", "category": "Automation", "salesperson": "Leo", "units": 3, "revenue": 900.0},
    ]).to_csv(in_dir / "batch_a.csv", index=False)

    pd.DataFrame([
        {"date": "2026-11-01", "region": "US", "category": "Analytics", "salesperson": "Mia", "units": 5, "revenue": 1250.0},
        {"date": "2026-11-03", "region": "APAC", "category": "Analytics", "salesperson": "Ken", "units": 4, "revenue": 1000.0},
    ]).to_excel(in_dir / "batch_b.xlsx", index=False)

    out_xlsx = tmp_path / "out" / "master_report.xlsx"
    run_pipeline(in_dir, out_xlsx)

    assert out_xlsx.exists()
    wb = openpyxl.load_workbook(out_xlsx)
    assert wb.sheetnames == ["Summary", "Cleaned_Data"]

    ws_sum = wb["Summary"]
    assert ws_sum.auto_filter.ref == "A1:E3"
    assert len(ws_sum._charts) == 1
    # Grand total revenue = 1250 + 900 + 1000 = 3150 (duplicate removed)
    assert ws_sum["D4"].value == pytest.approx(3150.0)

    ws_data = wb["Cleaned_Data"]
    assert ws_data.max_row == 4  # 1 header + 3 deduplicated rows


def test_build_summary_shares() -> None:
    df = pd.DataFrame([
        {"date": "2026-11-01", "region": "US", "category": "A", "salesperson": "X", "units": 2, "revenue": 300.0},
        {"date": "2026-11-02", "region": "US", "category": "B", "salesperson": "Y", "units": 1, "revenue": 100.0},
    ])
    summary = build_summary(df)
    assert list(summary["category"]) == ["A", "B"]
    assert list(summary["revenue_share_pct"]) == [75.0, 25.0]

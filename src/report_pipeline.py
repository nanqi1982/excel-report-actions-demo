"""Clean, modular Excel & CSV reporting pipeline using pandas + openpyxl."""
from __future__ import annotations

import argparse
import logging
from pathlib import Path
from typing import Iterable

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

LOGGER = logging.getLogger("excel_reporter")

REQUIRED_COLUMNS = ("date", "region", "category", "salesperson", "units", "revenue")


def configure_logging(level: int = logging.INFO) -> None:
    logging.basicConfig(
        level=level,
        format="%(asctime)s | %(levelname)-8s | %(name)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )


def load_input_files(input_dir: Path) -> pd.DataFrame:
    """Read and concatenate all .csv and .xlsx files from input_dir."""
    if not input_dir.exists():
        raise FileNotFoundError(f"Input directory does not exist: {input_dir}")

    files: list[Path] = sorted(
        p for p in input_dir.iterdir()
        if p.is_file() and p.suffix.lower() in {".csv", ".xlsx", ".xls"} and not p.name.startswith("~$")
    )
    if not files:
        raise ValueError(f"No CSV or Excel input files found in {input_dir}")

    frames: list[pd.DataFrame] = []
    for path in files:
        try:
            LOGGER.info("Reading input file: %s", path.name)
            df = pd.read_csv(path) if path.suffix.lower() == ".csv" else pd.read_excel(path)
            df.columns = [str(c).strip().lower() for c in df.columns]
            df["source_file"] = path.name
            frames.append(df)
        except Exception as exc:
            LOGGER.error("Failed reading %s: %s", path.name, exc)
            raise RuntimeError(f"Malformed input file {path.name}") from exc

    return pd.concat(frames, ignore_index=True)


def clean_records(raw_df: pd.DataFrame) -> pd.DataFrame:
    """Normalize dates, fill/handle blank values, validate numeric columns, and deduplicate."""
    missing = [col for col in REQUIRED_COLUMNS if col not in raw_df.columns]
    if missing:
        raise ValueError(f"Missing required columns: {missing}")

    df = raw_df.copy()

    # Standardize text fields and fill blank categorical values cleanly
    for col, fallback in (("region", "Unassigned"), ("category", "Uncategorized"), ("salesperson", "Unknown")):
        df[col] = (
            df[col]
            .astype("string")
            .str.strip()
            .replace({"": pd.NA, "nan": pd.NA, "None": pd.NA})
            .fillna(fallback)
        )

    # Parse mixed date formats into strict ISO YYYY-MM-DD
    parsed_dates = pd.to_datetime(df["date"], format="mixed", errors="coerce")
    dropped_bad_dates = int(parsed_dates.isna().sum())
    if dropped_bad_dates:
        LOGGER.warning("Dropping %d row(s) with unparseable dates", dropped_bad_dates)
    df["date"] = parsed_dates
    df = df.dropna(subset=["date"]).copy()
    df["date"] = df["date"].dt.strftime("%Y-%m-%d")

    # Coerce numeric columns and handle blank numeric cells as 0
    df["units"] = pd.to_numeric(df["units"], errors="coerce").fillna(0).astype(int)
    df["revenue"] = pd.to_numeric(df["revenue"], errors="coerce").fillna(0.0).round(2)

    # Deduplicate across business key columns
    before = len(df)
    df = df.drop_duplicates(subset=list(REQUIRED_COLUMNS), keep="first").sort_values(
        by=["date", "category", "region"]
    ).reset_index(drop=True)
    LOGGER.info("Cleaned %d -> %d rows (removed %d duplicates)", before, len(df), before - len(df))
    return df


def build_summary(clean_df: pd.DataFrame) -> pd.DataFrame:
    """Create a pivot-style summary by category with total units, revenue, and share %."""
    grouped = (
        clean_df.groupby("category", as_index=False)
        .agg(
            transactions=("revenue", "count"),
            total_units=("units", "sum"),
            total_revenue=("revenue", "sum"),
        )
        .sort_values(by="total_revenue", ascending=False)
        .reset_index(drop=True)
    )
    grand_rev = float(grouped["total_revenue"].sum()) or 1.0
    grouped["revenue_share_pct"] = ((grouped["total_revenue"] / grand_rev) * 100.0).round(2)
    return grouped


def _auto_fit_columns(ws, padding: int = 4) -> None:
    for col_cells in ws.columns:
        col_letter = get_column_letter(col_cells[0].column)
        max_len = max(len(str(cell.value or "")) for cell in col_cells)
        ws.column_dimensions[col_letter].width = min(max(max_len + padding, 12), 42)


def _style_header_row(ws, col_count: int) -> None:
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    thin = Side(border_style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for col_idx in range(1, col_count + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    ws.row_dimensions[1].height = 24


def export_master_workbook(clean_df: pd.DataFrame, summary_df: pd.DataFrame, output_path: Path) -> Path:
    """Write formatted Master Report (.xlsx) with Summary sheet + embedded chart + Cleaned Data sheet."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    # 1. Summary Sheet (Pivot-style totals + BarChart)
    ws_sum = wb.active
    ws_sum.title = "Summary"
    sum_headers = ["Category", "Transactions", "Total Units", "Total Revenue ($)", "Revenue Share (%)"]
    ws_sum.append(sum_headers)

    for row in summary_df.itertuples(index=False):
        ws_sum.append([
            row.category,
            int(row.transactions),
            int(row.total_units),
            float(row.total_revenue),
            float(row.revenue_share_pct) / 100.0,
        ])

    # Grand Total footer row
    total_row_idx = len(summary_df) + 2
    ws_sum.append([
        "Grand Total",
        int(summary_df["transactions"].sum()),
        int(summary_df["total_units"].sum()),
        float(summary_df["total_revenue"].sum()),
        1.0,
    ])
    total_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    for col_idx in range(1, len(sum_headers) + 1):
        c = ws_sum.cell(row=total_row_idx, column=col_idx)
        c.font = Font(bold=True)
        c.fill = total_fill

    for r_idx in range(2, total_row_idx + 1):
        ws_sum.cell(row=r_idx, column=3).number_format = "#,##0"
        ws_sum.cell(row=r_idx, column=4).number_format = "$#,##0.00"
        ws_sum.cell(row=r_idx, column=5).number_format = "0.0%"

    _style_header_row(ws_sum, len(sum_headers))
    ws_sum.auto_filter.ref = f"A1:E{total_row_idx - 1}"
    ws_sum.freeze_panes = "A2"
    _auto_fit_columns(ws_sum)

    if len(summary_df) >= 1:
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = "Total Revenue by Category ($)"
        chart.y_axis.title = "Revenue (USD)"
        chart.x_axis.title = "Category"
        data_ref = Reference(ws_sum, min_col=4, min_row=1, max_row=len(summary_df) + 1)
        cats_ref = Reference(ws_sum, min_col=1, min_row=2, max_row=len(summary_df) + 1)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        chart.legend = None
        chart.width = 16
        chart.height = 10
        ws_sum.add_chart(chart, "G2")

    # 2. Cleaned Master Data Sheet
    ws_data = wb.create_sheet(title="Cleaned_Data")
    data_cols: Iterable[str] = ["date", "region", "category", "salesperson", "units", "revenue", "source_file"]
    pretty_headers = ["Date (ISO)", "Region", "Category", "Salesperson", "Units", "Revenue ($)", "Source File"]
    ws_data.append(pretty_headers)

    for rec in clean_df[list(data_cols)].itertuples(index=False):
        ws_data.append(list(rec))

    for r_idx in range(2, len(clean_df) + 2):
        ws_data.cell(row=r_idx, column=5).number_format = "#,##0"
        ws_data.cell(row=r_idx, column=6).number_format = "$#,##0.00"

    _style_header_row(ws_data, len(pretty_headers))
    ws_data.auto_filter.ref = f"A1:G{len(clean_df) + 1}"
    ws_data.freeze_panes = "A2"
    _auto_fit_columns(ws_data)

    wb.save(output_path)
    LOGGER.info("Master Excel report generated at %s", output_path)
    return output_path


def run_pipeline(input_dir: Path, output_file: Path) -> Path:
    raw = load_input_files(input_dir)
    cleaned = clean_records(raw)
    summary = build_summary(cleaned)
    return export_master_workbook(cleaned, summary, output_file)


def main() -> None:
    parser = argparse.ArgumentParser(description="Automated Multi-File Excel & CSV Report Generator")
    parser.add_argument("--input-dir", type=Path, default=Path("data/input"), help="Folder with CSV/XLSX files")
    parser.add_argument("--output", type=Path, default=Path("output/master_report.xlsx"), help="Output .xlsx path")
    args = parser.parse_args()

    configure_logging()
    run_pipeline(args.input_dir, args.output)


if __name__ == "__main__":
    main()

"""
Excel Batch Processor
Merges multiple Excel files, cleans data, and generates a summary report.
"""

import pandas as pd
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.chart import BarChart, Reference
import logging
from datetime import datetime

logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s %(message)s')
logger = logging.getLogger(__name__)


def load_all_excels(folder: str) -> pd.DataFrame:
    """Load and merge all .xlsx files in a folder."""
    folder = Path(folder)
    dfs = []
    for f in folder.glob("*.xlsx"):
        logger.info(f"Loading: {f.name}")
        df = pd.read_excel(f, engine="openpyxl")
        df["source_file"] = f.name
        dfs.append(df)
    if not dfs:
        raise FileNotFoundError(f"No .xlsx files found in {folder}")
    merged = pd.concat(dfs, ignore_index=True)
    logger.info(f"Merged {len(dfs)} files → {len(merged)} rows total")
    return merged


def clean_data(df: pd.DataFrame) -> pd.DataFrame:
    """Standard cleaning: strip whitespace, drop full duplicates, fill blanks."""
    original_len = len(df)
    # Strip string columns
    str_cols = df.select_dtypes(include="object").columns
    df[str_cols] = df[str_cols].apply(lambda c: c.str.strip())
    # Drop full duplicates
    df = df.drop_duplicates()
    # Forward fill within groups if 'category' exists
    if "category" in df.columns:
        df["category"] = df["category"].ffill()
    dropped = original_len - len(df)
    logger.info(f"Cleaned: removed {dropped} duplicate rows")
    return df.reset_index(drop=True)


def generate_summary(df: pd.DataFrame, value_col: str = "amount") -> pd.DataFrame:
    """Aggregate by category and compute key stats."""
    if value_col not in df.columns:
        logger.warning(f"Column '{value_col}' not found, skipping summary")
        return pd.DataFrame()
    group_col = "category" if "category" in df.columns else df.columns[0]
    summary = df.groupby(group_col)[value_col].agg(
        total="sum", average="mean", count="count", max_val="max", min_val="min"
    ).round(2).reset_index()
    summary.columns = [group_col, "Total", "Average", "Count", "Max", "Min"]
    return summary


def export_report(df: pd.DataFrame, summary: pd.DataFrame, output_path: str = "report.xlsx"):
    """Write formatted Excel report with data + summary + bar chart."""
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Data", index=False)
        if not summary.empty:
            summary.to_excel(writer, sheet_name="Summary", index=False)

    # Post-process formatting
    wb = load_workbook(output_path)

    header_fill = PatternFill("solid", fgColor="2E86AB")
    header_font = Font(bold=True, color="FFFFFF")
    alt_fill = PatternFill("solid", fgColor="F0F4F8")
    thin = Side(border_style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for col in ws.iter_cols(min_row=1, max_row=1):
            for cell in col:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center")
        for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
            fill = alt_fill if row_idx % 2 == 0 else PatternFill()
            for cell in row:
                cell.fill = fill
                cell.border = border
        for col in ws.columns:
            max_len = max(len(str(c.value or "")) for c in col) + 4
            ws.column_dimensions[col[0].column_letter].width = min(max_len, 30)

    # Add bar chart to Summary sheet
    if "Summary" in wb.sheetnames and not summary.empty:
        ws = wb["Summary"]
        chart = BarChart()
        chart.type = "col"
        chart.title = "Total by Category"
        chart.y_axis.title = "Total"
        chart.x_axis.title = "Category"
        data = Reference(ws, min_col=2, max_col=2, min_row=1, max_row=len(summary) + 1)
        cats = Reference(ws, min_col=1, min_row=2, max_row=len(summary) + 1)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.shape = 4
        ws.add_chart(chart, "H2")

    wb.save(output_path)
    logger.info(f"Report saved: {output_path}")


if __name__ == "__main__":
    import sys
    folder = sys.argv[1] if len(sys.argv) > 1 else "input"
    output = sys.argv[2] if len(sys.argv) > 2 else f"report_{datetime.now():%Y%m%d_%H%M%S}.xlsx"

    df = load_all_excels(folder)
    df = clean_data(df)
    summary = generate_summary(df)
    export_report(df, summary, output)
    print(f"Done! Report: {output}")

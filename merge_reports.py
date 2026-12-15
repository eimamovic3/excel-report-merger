"""
Excel Report Merger
-------------------
Combines many Excel files with the same layout (for example monthly sales
from several shops) into one clean report with summary sheets.

Usage:
    python merge_reports.py <input_folder> <output_file.xlsx>

Example:
    python merge_reports.py sample_data report.xlsx
"""

import sys
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# Columns every input file must have
REQUIRED_COLUMNS = ["Date", "Product", "Quantity", "Unit Price"]


def read_all_files(folder: Path) -> pd.DataFrame:
    """Read every .xlsx file in the folder and stack them into one table."""
    frames = []
    for file in sorted(folder.glob("*.xlsx")):
        if file.name.startswith("~$"):  # skip Excel lock files
            continue
        df = pd.read_excel(file)

        missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
        if missing:
            print(f"Skipping {file.name}: missing columns {missing}")
            continue

        df["Source File"] = file.stem  # remember where each row came from
        frames.append(df)
        print(f"Read {len(df):>4} rows from {file.name}")

    if not frames:
        raise SystemExit("No valid .xlsx files found.")
    return pd.concat(frames, ignore_index=True)


def clean(df: pd.DataFrame) -> pd.DataFrame:
    """Fix common problems: empty rows, extra spaces, wrong types, duplicates."""
    df = df.dropna(how="all")
    df["Product"] = df["Product"].astype(str).str.strip().str.title()
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    df["Quantity"] = pd.to_numeric(df["Quantity"], errors="coerce").fillna(0)
    df["Unit Price"] = pd.to_numeric(df["Unit Price"], errors="coerce").fillna(0)
    df = df.drop_duplicates()
    df["Total"] = df["Quantity"] * df["Unit Price"]
    return df.sort_values("Date")


def build_summaries(df: pd.DataFrame) -> dict:
    """Create the summary tables that go into the report."""
    by_product = (
        df.groupby("Product", as_index=False)[["Quantity", "Total"]]
        .sum()
        .sort_values("Total", ascending=False)
    )
    by_source = (
        df.groupby("Source File", as_index=False)[["Quantity", "Total"]]
        .sum()
        .sort_values("Total", ascending=False)
    )
    by_month = (
        df.assign(Month=df["Date"].dt.to_period("M").astype(str))
        .groupby("Month", as_index=False)[["Quantity", "Total"]]
        .sum()
    )
    return {"By Product": by_product, "By Source": by_source, "By Month": by_month}


def format_workbook(path: Path) -> None:
    """Make every sheet look professional: bold header, colours, widths."""
    wb = load_workbook(path)
    header_fill = PatternFill("solid", start_color="1F4E78")
    for ws in wb.worksheets:
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center")
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        for col_idx, col in enumerate(ws.columns, start=1):
            header = str(col[0].value)
            width = max(len(str(c.value)) if c.value is not None else 0 for c in col)
            ws.column_dimensions[get_column_letter(col_idx)].width = min(width + 3, 40)
            for cell in col[1:]:
                if header in ("Unit Price", "Total"):
                    cell.number_format = "#,##0.00"
                elif header == "Date":
                    cell.number_format = "dd.mm.yyyy"
    wb.save(path)


def main() -> None:
    if len(sys.argv) != 3:
        print(__doc__)
        sys.exit(1)

    folder, output = Path(sys.argv[1]), Path(sys.argv[2])
    df = clean(read_all_files(folder))
    summaries = build_summaries(df)

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for name, table in summaries.items():
            table.to_excel(writer, sheet_name=name, index=False)
        df.to_excel(writer, sheet_name="All Data", index=False)

    format_workbook(output)
    print(f"\nDone: {len(df)} rows -> {output}")
    print(f"Grand total: {df['Total'].sum():,.2f}")


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
"""Data Cleaner Pro - a small command-line tool for cleaning CSV and Excel files.

Install dependencies with: pip install -r requirements.txt
Run a demo:              python data_cleaner_pro.py
Clean a CSV file:        python data_cleaner_pro.py input.csv -o cleaned.xlsx
Clean an Excel file:     python data_cleaner_pro.py input.xlsx --sheet 0
"""

from __future__ import annotations

import argparse
import logging
import re
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo

LOGGER = logging.getLogger("data_cleaner_pro")
SUPPORTED_INPUTS = {".csv", ".xlsx", ".xls"}
EMAIL_PATTERN = re.compile(
    r"^[A-Z0-9.!#$%&'*+/=?^_`{|}~-]+@[A-Z0-9-]+(?:\.[A-Z0-9-]+)+$",
    re.IGNORECASE,
)

# Exact, normalized column names only. Substring matching can corrupt fields such
# as Candidate, Package, or Message, so unknown names are deliberately left alone.
DATE_COLUMNS = {
    "date", "order date", "joining date", "start date", "end date",
    "created date", "updated date", "created at", "updated at",
    "date of birth", "dob", "timestamp", "datetime",
}
NUMBER_COLUMNS = {
    "amount", "total amount", "price", "unit price", "total price",
    "total", "qty", "quantity", "salary", "revenue", "monthly revenue",
    "monthly revenue inr", "cost", "balance", "age", "discount",
    "tax", "percentage", "score", "marks", "units", "stock",
}


def _normalise_column_name(column_name: str) -> str:
    """Return a comparable name without changing the original DataFrame label."""
    value = str(column_name).strip().casefold()
    value = re.sub(r"[_-]+", " ", value)
    return re.sub(r"[^a-z0-9]+", " ", value).strip()


def _infer_column_kind(column_name: str) -> str | None:
    """Infer a type only for a known column name; otherwise return None."""
    name = _normalise_column_name(column_name)
    if name in DATE_COLUMNS:
        return "date"
    if name in NUMBER_COLUMNS:
        return "number"
    return None


def create_demo_file(path: Path) -> Path:
    """Create a small sample CSV with a few common data-quality issues."""
    path.parent.mkdir(parents=True, exist_ok=True)
    rows = [
        ["  rahul sharma ", "RAHUL@GMAIL.COM", "delhi", "2,500", "2026-01-05", "Candidate A"],
        ["Priya Singh", "priya@gmail.com", "MUMBAI ", "1800", "2026-01-07", "Package Premium"],
        ["rahul sharma", "rahul@gmail.com", "Delhi", "2,500", "2026-01-05", "Message received"],
        ["amit verma", "not-an-email", "pune", "abc", "2026-01-09", "Candidate B"],
        ["Neha Gupta", None, None, "3200", "2026-01-11", None],
        [None, None, None, None, None, None],
    ]
    pd.DataFrame(
        rows,
        columns=["Name", "Email", "City", "Amount", "Date", "Notes"],
    ).to_csv(path, index=False, encoding="utf-8-sig")
    return path


def load_file(path: Path, sheet: str | int = 0) -> pd.DataFrame:
    """Load CSV/XLSX/XLS data and validate the column structure."""
    if not path.exists():
        raise FileNotFoundError(f"Input file not found: {path}")
    if not path.is_file():
        raise ValueError(f"Input path is not a file: {path}")

    suffix = path.suffix.casefold()
    if suffix not in SUPPORTED_INPUTS:
        raise ValueError("Unsupported input format. Use CSV, XLSX, or XLS.")

    if suffix == ".csv":
        try:
            frame = pd.read_csv(path, encoding="utf-8-sig")
        except UnicodeDecodeError:
            frame = pd.read_csv(path, encoding="latin-1")
    else:
        frame = pd.read_excel(path, sheet_name=sheet)

    if not isinstance(frame, pd.DataFrame):
        raise ValueError("The selected Excel sheet did not return a data table.")
    if len(frame.columns) == 0:
        raise ValueError("The input file has no columns.")
    if frame.columns.duplicated().any():
        duplicates = frame.columns[frame.columns.duplicated()].astype(str).tolist()
        raise ValueError(f"Duplicate column names found: {duplicates}")
    return frame


def _normalise_missing_tokens(series: pd.Series) -> pd.Series:
    """Convert common blank markers to missing values in text columns."""
    if not (pd.api.types.is_object_dtype(series) or pd.api.types.is_string_dtype(series)):
        return series
    cleaned = series.map(lambda value: value.strip() if isinstance(value, str) else value)
    placeholders = {"", "n/a", "na", "null", "none", "nan", "-", "--"}
    return cleaned.map(
        lambda value: pd.NA
        if isinstance(value, str) and value.casefold() in placeholders
        else value
    )


def _parse_numeric(series: pd.Series) -> pd.Series:
    """Convert common numeric text formats without changing unrelated columns."""
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce")
    values = series.astype("string").str.strip()
    values = values.str.replace(r"^[₹$€£]\s*", "", regex=True)
    values = values.str.replace(",", "", regex=False)
    values = values.str.replace(r"\s+", "", regex=True)
    # Parentheses are a common accounting notation for negative values.
    values = values.str.replace(r"^\((.+)\)$", r"-\1", regex=True)
    return pd.to_numeric(values, errors="coerce")


def _parse_dates(series: pd.Series, date_format: str | None = None) -> pd.Series:
    if pd.api.types.is_datetime64_any_dtype(series):
        return pd.to_datetime(series, errors="coerce")
    if date_format:
        return pd.to_datetime(series, format=date_format, errors="coerce")
    return pd.to_datetime(series, errors="coerce")


def clean_data(
    raw_df: pd.DataFrame,
    *,
    dedupe_on: list[str] | None = None,
    text_case: str = "smart",
    missing_text: str = "keep",
    missing_number: str = "keep",
    date_format: str | None = None,
) -> tuple[pd.DataFrame, dict[str, Any], pd.DataFrame, pd.DataFrame]:
    """Clean a DataFrame and return data, summary, quality report, and action log.

    Missing values are kept by default. Filling them is optional because replacing
    unknown values with zero or text can change the meaning of a dataset.
    """
    if not isinstance(raw_df, pd.DataFrame):
        raise TypeError("raw_df must be a pandas DataFrame.")
    if len(raw_df.columns) == 0:
        raise ValueError("The input dataset has no columns.")
    if text_case not in {"smart", "keep", "title", "lower", "upper"}:
        raise ValueError("Invalid text_case option.")
    if missing_text not in {"keep", "placeholder"}:
        raise ValueError("Invalid missing_text option.")
    if missing_number not in {"keep", "zero", "mean", "median"}:
        raise ValueError("Invalid missing_number option.")

    frame = raw_df.copy()
    original_rows, original_columns = len(frame), len(frame.columns)
    log_entries: list[dict[str, str]] = []

    old_columns = list(frame.columns)
    frame.columns = [str(column).strip() for column in frame.columns]
    if len(set(frame.columns)) != len(frame.columns):
        raise ValueError("Column names become duplicated after trimming whitespace.")
    for old, new in zip(old_columns, frame.columns):
        if str(old) != new:
            log_entries.append({"Action": "Column name trimmed", "Details": f"{old!r} -> {new!r}"})

    # Normalise whitespace and common missing-value markers in text columns.
    text_columns = frame.select_dtypes(include=["object", "string"]).columns
    for column in text_columns:
        before = int(frame[column].isna().sum())
        frame[column] = _normalise_missing_tokens(frame[column])
        added = int(frame[column].isna().sum()) - before
        if added:
            log_entries.append({
                "Action": "Missing markers normalised",
                "Details": f"{column}: {added} value(s)",
            })

    # Apply casing only to selected text fields or when explicitly requested.
    smart_title_fields = {
        "name", "first name", "last name", "full name", "city", "country", "state"
    }
    for column in frame.columns:
        if not (pd.api.types.is_object_dtype(frame[column]) or pd.api.types.is_string_dtype(frame[column])):
            continue
        name = _normalise_column_name(column)
        if name in {"email", "e mail"}:
            frame[column] = frame[column].map(
                lambda value: value.strip().lower() if isinstance(value, str) else value
            )
        elif text_case == "lower":
            frame[column] = frame[column].map(
                lambda value: value.lower() if isinstance(value, str) else value
            )
        elif text_case == "upper":
            frame[column] = frame[column].map(
                lambda value: value.upper() if isinstance(value, str) else value
            )
        elif text_case == "title" or (text_case == "smart" and name in smart_title_fields):
            frame[column] = frame[column].map(
                lambda value: value.title() if isinstance(value, str) else value
            )

    conversion_issues: list[dict[str, Any]] = []
    for column in frame.columns:
        kind = _infer_column_kind(column)
        if kind == "number":
            before_missing = int(frame[column].isna().sum())
            converted = _parse_numeric(frame[column])
            invalid_count = max(0, int(converted.isna().sum()) - before_missing)
            frame[column] = converted
            if invalid_count:
                conversion_issues.append({
                    "Column": column, "Issue": "Invalid numeric values", "Count": invalid_count
                })
        elif kind == "date":
            before_missing = int(frame[column].isna().sum())
            converted = _parse_dates(frame[column], date_format)
            invalid_count = max(0, int(converted.isna().sum()) - before_missing)
            frame[column] = converted
            if invalid_count:
                conversion_issues.append({
                    "Column": column, "Issue": "Invalid date values", "Count": invalid_count
                })

    empty_rows = int(frame.isna().all(axis=1).sum())
    frame = frame.dropna(how="all").copy()
    if empty_rows:
        log_entries.append({"Action": "Empty rows removed", "Details": str(empty_rows)})

    if dedupe_on:
        missing_columns = [column for column in dedupe_on if column not in frame.columns]
        if missing_columns:
            raise ValueError(f"Unknown deduplication column(s): {missing_columns}")
        subset: list[str] | None = dedupe_on
    else:
        subset = None
    before_dedupe = len(frame)
    frame = frame.drop_duplicates(subset=subset, keep="first").copy()
    duplicates_removed = before_dedupe - len(frame)
    if duplicates_removed:
        log_entries.append({"Action": "Duplicate rows removed", "Details": str(duplicates_removed)})

    # Snapshot quality before optional filling, so the report shows source issues.
    quality_rows: list[dict[str, Any]] = []
    for column in frame.columns:
        missing_count = int(frame[column].isna().sum())
        quality_rows.append({
            "Column": column,
            "Data type": str(frame[column].dtype),
            "Missing values": missing_count,
            "Unique values": int(frame[column].nunique(dropna=True)),
            "Completeness (%)": round(
                100 * (len(frame) - missing_count) / len(frame), 1
            ) if len(frame) else 100.0,
        })

    # Flag invalid email-like values without deleting them.
    for column in frame.columns:
        if "email" in str(column).casefold():
            nonempty = frame[column].dropna().astype(str)
            invalid = int((~nonempty.map(lambda value: bool(EMAIL_PATTERN.fullmatch(value.strip())))).sum())
            if invalid:
                conversion_issues.append({
                    "Column": column, "Issue": "Invalid email format (flagged only)", "Count": invalid
                })

    if conversion_issues and not quality_rows:
        quality_rows = [{"Column": column} for column in frame.columns]
    quality_df = pd.DataFrame(quality_rows)
    if conversion_issues and not quality_df.empty:
        issues = pd.DataFrame(conversion_issues).rename(columns={"Issue": "Data quality issue"})
        issues = issues.pivot_table(
            index="Column", columns="Data quality issue", values="Count", aggfunc="sum", fill_value=0
        ).reset_index()
        quality_df = quality_df.merge(issues, on="Column", how="left")
        issue_columns = [column for column in quality_df.columns if column not in {
            "Column", "Data type", "Missing values", "Unique values", "Completeness (%)"
        }]
        for column in issue_columns:
            quality_df[column] = quality_df[column].fillna(0).astype(int)

    missing_before_fill = int(frame.isna().sum().sum())
    for column in frame.columns:
        if pd.api.types.is_numeric_dtype(frame[column]):
            if missing_number == "zero":
                frame[column] = frame[column].fillna(0)
            elif missing_number == "mean" and frame[column].notna().any():
                frame[column] = frame[column].fillna(frame[column].mean())
            elif missing_number == "median" and frame[column].notna().any():
                frame[column] = frame[column].fillna(frame[column].median())
        elif not pd.api.types.is_datetime64_any_dtype(frame[column]) and missing_text == "placeholder":
            frame[column] = frame[column].fillna("Not provided")

    summary: dict[str, Any] = {
        "Generated at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "Rows before cleaning": original_rows,
        "Columns": original_columns,
        "Empty rows removed": empty_rows,
        "Duplicate rows removed": duplicates_removed,
        "Missing values before filling": missing_before_fill,
        "Rows after cleaning": len(frame),
        "Columns after cleaning": len(frame.columns),
        "Missing values remaining": int(frame.isna().sum().sum()),
    }
    log_df = pd.DataFrame(log_entries, columns=["Action", "Details"])
    if log_df.empty:
        log_df = pd.DataFrame([{
            "Action": "No changes recorded",
            "Details": "No structural changes were needed for this dataset.",
        }])
    return frame, summary, quality_df, log_df


def _format_worksheet(worksheet, table_name: str | None = None) -> None:
    """Apply readable formatting to an exported worksheet."""
    worksheet.freeze_panes = "A2"
    worksheet.sheet_view.showGridLines = False
    header_fill = PatternFill("solid", fgColor="17365D")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    worksheet.row_dimensions[1].height = 28

    for cells in worksheet.columns:
        sample = [len(str(cell.value)) if cell.value is not None else 0 for cell in cells[:200]]
        width = min(max(max(sample, default=9) + 3, 12), 42)
        worksheet.column_dimensions[cells[0].column_letter].width = width

    if table_name and worksheet.max_row >= 2 and worksheet.max_column >= 1:
        table = Table(displayName=table_name, ref=worksheet.dimensions)
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False,
            showRowStripes=True, showColumnStripes=False,
        )
        worksheet.add_table(table)


def export_excel(
    cleaned_df: pd.DataFrame,
    summary: dict[str, Any],
    quality_df: pd.DataFrame,
    log_df: pd.DataFrame,
    output_path: Path,
) -> None:
    """Write the cleaned data and supporting reports to an Excel workbook."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl", datetime_format="yyyy-mm-dd") as writer:
        cleaned_df.to_excel(writer, sheet_name="Clean Data", index=False)
        pd.DataFrame(summary.items(), columns=["Metric", "Result"]).to_excel(
            writer, sheet_name="Summary", index=False
        )
        quality_df.to_excel(writer, sheet_name="Data Quality", index=False)
        log_df.to_excel(writer, sheet_name="Cleaning Log", index=False)
        for sheet, table in [
            ("Clean Data", "CleanDataTable"),
            ("Data Quality", "DataQualityTable"),
            ("Cleaning Log", "CleaningLogTable"),
        ]:
            _format_worksheet(writer.sheets[sheet], table)
        _format_worksheet(writer.sheets["Summary"])


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Clean CSV/Excel files and create a data-quality workbook.",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument("input", nargs="?", help="Input CSV/XLSX/XLS file; omit to run the demo.")
    parser.add_argument("-o", "--output", default="cleaned_report.xlsx", help="Output .xlsx file.")
    parser.add_argument("--sheet", default="0", help="Excel sheet name or zero-based sheet index.")
    parser.add_argument("--dedupe-on", nargs="+", help="Columns used to identify duplicate records.")
    parser.add_argument("--text-case", choices=["smart", "keep", "title", "lower", "upper"], default="smart")
    parser.add_argument("--missing-text", choices=["keep", "placeholder"], default="keep")
    parser.add_argument("--missing-number", choices=["keep", "zero", "mean", "median"], default="keep")
    parser.add_argument("--date-format", help="Optional date format, for example %d/%m/%Y.")
    parser.add_argument("--log-level", choices=["DEBUG", "INFO", "WARNING", "ERROR"], default="INFO")
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    logging.basicConfig(level=getattr(logging, args.log_level), format="%(levelname)s: %(message)s")
    try:
        input_path = Path(args.input) if args.input else create_demo_file(Path("messy_data.csv"))
        output_path = Path(args.output)
        sheet: str | int = int(args.sheet) if str(args.sheet).isdigit() else args.sheet

        if input_path.resolve() == output_path.resolve():
            raise ValueError("Input and output paths must be different.")
        if output_path.suffix.casefold() != ".xlsx":
            raise ValueError("Output must use the .xlsx extension.")

        raw = load_file(input_path, sheet=sheet)
        cleaned, summary, quality, log = clean_data(
            raw,
            dedupe_on=args.dedupe_on,
            text_case=args.text_case,
            missing_text=args.missing_text,
            missing_number=args.missing_number,
            date_format=args.date_format,
        )
        export_excel(cleaned, summary, quality, log, output_path)

        LOGGER.info("Input: %s", input_path)
        LOGGER.info("Output: %s", output_path.resolve())
        print("\nCLEANING SUMMARY")
        print("-" * 40)
        for metric, value in summary.items():
            print(f"{metric:<32} {value}")
        return 0
    except (FileNotFoundError, PermissionError, ValueError, OSError, ImportError) as error:
        LOGGER.error("%s", error)
        return 1


if __name__ == "__main__":
    sys.exit(main())

import re
from pathlib import Path

import pandas as pd


def normalize_text(value: object, fallback: str = "") -> str:
    """Collapse extra internal spaces and apply clean Title Case."""
    if pd.isna(value) or not str(value).strip():
        return fallback
    cleaned = re.sub(r"\s+", " ", str(value).strip())
    return cleaned.title()


def normalize_postcode(value: object) -> str:
    """Standardize UK-style postcodes to uppercase with a single space before the last 3 chars."""
    if pd.isna(value) or not str(value).strip():
        return "Missing"
    compact = re.sub(r"\s+", "", str(value).strip().upper())
    if len(compact) > 3:
        return f"{compact[:-3]} {compact[-3:]}"
    return compact


def normalize_phone(value: object) -> str:
    """Strip punctuation from phone numbers while keeping digits and leading plus signs."""
    if pd.isna(value) or not str(value).strip():
        return "Not Provided"
    digits_only = re.sub(r"[^\d+]", "", str(value).strip())
    return digits_only if digits_only else "Not Provided"


def clean_currency_value(value: object) -> float:
    """Convert currency strings with symbols or commas into clean floats."""
    if pd.isna(value) or not str(value).strip():
        return 0.0
    numeric = re.sub(r"[£$,\s]", "", str(value).strip())
    try:
        return round(float(numeric), 2)
    except ValueError:
        return 0.0


def process_workbook(input_path: Path, output_path: Path) -> None:
    """Read all sheets from an Excel workbook, clean records, and export a master report."""
    sheets_dict = pd.read_excel(input_path, sheet_name=None, dtype=str)
    combined_frames = []

    for sheet_name, df in sheets_dict.items():
        df = df.copy()
        df["source_sheet"] = sheet_name
        combined_frames.append(df)

    master_df = pd.concat(combined_frames, ignore_index=True)

    # Standardize fields
    master_df["record_id"] = master_df["record_id"].fillna("").str.strip().str.upper()
    master_df["contact_name"] = master_df["contact_name"].apply(
        lambda x: normalize_text(x, fallback="Unknown Contact")
    )
    master_df["company"] = master_df["company"].apply(
        lambda x: normalize_text(x, fallback="Independent / Unlisted")
    )
    master_df["postcode"] = master_df["postcode"].apply(normalize_postcode)
    master_df["phone"] = master_df["phone"].apply(normalize_phone)
    master_df["invoice_amount"] = master_df["invoice_amount"].apply(
        clean_currency_value
    )

    # Remove duplicate records across sheets
    before_count = len(master_df)
    master_df = master_df.drop_duplicates(subset=["record_id"], keep="first").copy()
    duplicates_removed = before_count - len(master_df)

    # Build a branch-level summary table
    branch_summary = master_df.groupby("source_sheet", as_index=False).agg(
        unique_records=("record_id", "count"),
        total_invoiced=("invoice_amount", "sum"),
    )
    branch_summary["total_invoiced"] = branch_summary["total_invoiced"].round(2)

    # Export both tabs into a single clean Excel workbook
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        master_df.to_excel(writer, sheet_name="Cleaned_Master_Data", index=False)
        branch_summary.to_excel(writer, sheet_name="Branch_Summary", index=False)

    print(f"Processed {len(sheets_dict)} sheets into '{output_path}'.")
    print(
        f"Unique records saved: {len(master_df)} (Removed {duplicates_removed} duplicate(s)).\n"
    )
    print(branch_summary.to_string(index=False))


if __name__ == "__main__":
    source_file = Path("messy_client_records.xlsx")
    cleaned_file = Path("cleaned_master_report.xlsx")

    if source_file.exists():
        process_workbook(source_file, cleaned_file)
    else:
        print(
            f"Input file '{source_file}' not found. Run create_sample_workbook.py first."
        )

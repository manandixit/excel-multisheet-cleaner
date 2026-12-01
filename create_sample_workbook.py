# Run this once first to generate messy_client_records.xlsx for testing.

from pathlib import Path

import pandas as pd


def generate_sample_excel(output_path: Path) -> None:
    """Create a sample multi-sheet Excel workbook with realistic formatting errors."""
    north_branch = pd.DataFrame(
        [
            {
                "record_id": "REC-01",
                "contact_name": "  sarah jenkins ",
                "company": "acme logistics ltd",
                "postcode": "sw1a1aa",
                "phone": "020-7946-0921",
                "invoice_amount": "£1,250.50",
            },
            {
                "record_id": "REC-02",
                "contact_name": "DAVID MILLER",
                "company": "  Northstar Retail ",
                "postcode": "m1 1ae ",
                "phone": "(0161) 496 0182",
                "invoice_amount": "840",
            },
            {
                "record_id": "REC-01",
                "contact_name": "  sarah jenkins ",
                "company": "acme logistics ltd",
                "postcode": "sw1a1aa",
                "phone": "020-7946-0921",
                "invoice_amount": "£1,250.50",
            },
        ]
    )

    south_branch = pd.DataFrame(
        [
            {
                "record_id": "REC-03",
                "contact_name": "priya   patel",
                "company": "bayside dental group",
                "postcode": " bn1 1al",
                "phone": "01273.496.044",
                "invoice_amount": "£2,100.00",
            },
            {
                "record_id": "REC-04",
                "contact_name": "james o'connor",
                "company": "",
                "postcode": "",
                "phone": "",
                "invoice_amount": None,
            },
        ]
    )

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        north_branch.to_excel(writer, sheet_name="North_Branch", index=False)
        south_branch.to_excel(writer, sheet_name="South_Branch", index=False)

    print(f"Sample workbook created: '{output_path}'")


if __name__ == "__main__":
    generate_sample_excel(Path("messy_client_records.xlsx"))

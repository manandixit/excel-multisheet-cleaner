# Excel Multi-Sheet Cleaner

This is a Python script using Pandas, OpenPyXL, and Regex that reads multiple tabs inside a messy `.xlsx` Excel workbook, cleans and standardizes inconsistent entries, removes cross-sheet duplicates, and exports a consolidated two-tab Excel report.

Small businesses and administrative teams routinely maintain client and billing logs across separate Excel worksheets with inconsistent spacing, mixed-case text, unformatted postcodes/phone numbers, and duplicate entries. I built this utility to automate multi-sheet cleanup and generate a ready-to-use master workbook without manual copy-pasting.

## What it does

* **Consolidates multiple Excel tabs:** Reads every worksheet inside `messy_client_records.xlsx` and tags each row with its original sheet name (`source_sheet`).
* **Standardizes text, postcodes, and phone numbers:** Uses Regex to collapse extra spaces, apply consistent Title Case, format postcodes cleanly, and strip stray punctuation from phone numbers.
* **Cleans currency and removes duplicates:** Converts formatted currency strings (`£1,250.50`) into clean numeric values and drops duplicate `record_id` entries across sheets.
* **Exports a multi-tab `.xlsx` workbook:** Saves all cleaned records to the `Cleaned_Master_Data` tab and branch totals to the `Branch_Summary` tab inside `cleaned_master_report.xlsx`.

## Setup and usage

Install dependencies:

```bash
pip install -r requirements.txt
```

Generate the sample Excel workbook and run the cleaner:

```bash
python create_sample_workbook.py
python clean_workbook.py
```

## Example summary output

From the generated sample workbook, the script outputs the `Branch_Summary` tab:

```text
source_sheet  unique_records  total_invoiced
North_Branch               2         2090.50
South_Branch               2         2100.00
```

I developed this using Python 3.13, Pandas, and OpenPyXL on Windows 11.

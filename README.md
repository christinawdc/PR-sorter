# PR Sorter

A local Streamlit app for sorting Purchase Requisition Excel workbooks by manufacturer and SI/line number.

## Features
- Upload `.xlsx` or `.xlsm` workbooks.
- Select a worksheet and confirm the detected header row.
- Detect multiple manufacturer/brand columns and matching part-number columns.
- Detect common SI / Sr / line-number headings, with manual override.
- Review manufacturer names and merge them by editing the `Group name` column.
- Similarity matches are suggestions only; the app never merges automatically.
- Duplicate a source product into each manufacturer group it belongs to.
- Sort by approved manufacturer group (A–Z), then SI/line number ascending.
- Export a combined workbook, individual workbooks in a ZIP, and an audit CSV.
- No database: grouping decisions apply only to the current upload/session.

## Run locally

1. Install Python 3.10 or newer.
2. Open a terminal in this folder.
3. Install dependencies:

   ```bash
   python -m pip install -r requirements.txt
   ```

4. Start the app:

   ```bash
   streamlit run app.py
   ```

5. Open the local URL printed in the terminal (usually http://localhost:8501).

## Important notes
- The app processes one worksheet at a time. Upload the same workbook again to process another worksheet.
- The app copies source cell values and basic cell formatting into new output workbooks. Complex workbook features such as macros, pivot tables, embedded objects, and some merged-cell layouts may not be retained.
- Rows with no manufacturer value in the selected manufacturer columns are not included in manufacturer-sorted outputs.
- When a product has multiple manufacturers, it is included once in each distinct approved manufacturer group. The original row is retained, with two added audit columns: `Assigned Manufacturer` and `Assigned Manufacturer Part No.`
- Part-number pairing is based on matching numeric suffixes in headings (e.g. Manufacturer 2 ↔ MFR Part No. 2). If headings are unusual, review the selected columns carefully.
- SI/line numbers that are numeric sort numerically. Text values use natural-ish alphanumeric sorting. Blank SI values sort after numbered rows within each manufacturer.

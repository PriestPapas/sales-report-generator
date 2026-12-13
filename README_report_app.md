# Product Hourly Sales Report Generator

Streamlit web app that turns your raw transaction data (Abeokuta-style sheet) into the filtered **Report** matrix (AdjQty by Product × Hour 7:00–23:00) and lets you download it as Excel.

## Features

- **Upload** your raw data Excel file (or use the provided sample)
- **Filter by Location** (uses a `Location` column if present; otherwise a default name you set – put location names in column P or a dedicated Location column for multi-site work)
- **Filter by one or multiple Months** (or All) – values are summed
- **Filter by day**:
  - All days
  - Weekdays only
  - Weekends only
  - Specific day(s) of the week (Mon–Sun, multi-select)
- **Automatic time correction**: any time between 12:00 midnight and 6:59 am has 12 hours added (1am → 1pm, 2am → 2pm, …, 6am → 6pm)
- **Product name cleaning**: removes extra spaces and normalizes casing so “Peppered Chicken”, “ peppered chicken ”, “PEPPERED CHICKEN” all become the same product
- Preview the report table
- **Download** a professionally formatted Excel file

## How the numbers are calculated

- Uses **AdjQty** when present in the file.
- If missing, recomputes from Quantity + Unit:
  - Unit containing “half” → Quantity / 2
  - Unit containing “large” → Quantity × 1.5
  - otherwise → Quantity
- Hour is taken from the Time column and the midnight–6:59 rule is always applied.
- Month / Day / Week Type are taken from the file or derived from the date column.

## Quick start (VS Code / local)

```bash
# 1. Install dependencies
pip install -r requirements.txt

# 2. Run the app
streamlit run report_app.py
```

Your browser will open the app.  

- Upload your raw `.xlsx` (same structure as the Abeokuta sheet), **or**
- Place `Book1new.xlsx` next to `report_app.py` and tick “Use the provided Abeokuta sample data”.

Set the filters in the sidebar and click **Generate Report**, then download the Excel.

## Multi-location usage

1. Add a column named **Location** (or put the location name in column P and name the header “Location”).
2. Populate it for every row (e.g. Abeokuta, Lagos, Ibadan…).
3. Upload the file – the Location multi-select will list every distinct value.
4. Select the location(s) you want included in the report.

## Notes

- The original Excel Report sheet only supported a single month or “All” and a single day-type via nested IFs. This app supports **multiple months at once** and flexible day selection.
- Large files (300k+ rows) load in ~30–60 seconds the first time; subsequent filter changes are fast.
- Product names are cleaned automatically (extra spaces + Title Case). You can extend the cleaning rules inside `clean_item_name()` if you discover more variants.

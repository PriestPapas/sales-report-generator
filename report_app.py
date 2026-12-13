"""
Sales Report Generator
Upload raw transaction data and generate filtered hourly product sales reports (AdjQty)
matching the structure of the original Report sheet.
"""

import streamlit as st
import pandas as pd
import numpy as np
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill, NamedStyle
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.utils import get_column_letter
from datetime import datetime
import warnings
warnings.filterwarnings("ignore")

st.set_page_config(
    page_title="Sales Report Generator",
    page_icon="📊",
    layout="wide",
)

# --------------------------- Helpers ---------------------------

def clean_item_name(name):
    """Normalize product names: strip, collapse multiple spaces, consistent Title Case."""
    if pd.isna(name):
        return name
    s = str(name).strip()
    # Collapse any run of whitespace (spaces, tabs, etc.) into a single space
    s = " ".join(s.split())
    # Title Case so "peppered chicken", "Peppered Chicken", "PEPPERED CHICKEN" become the same
    s = s.title()
    # Fix common title-case quirks for this dataset (order matters)
    replacements = [
        ("Xl Vm-", "XL VM-"),
        ("Xl VM-", "XL VM-"),
        ("Vm-", "VM-"),
        ("Vm ", "VM "),
        ("F/Rice", "F/rice"),
        ("J/Rice", "J/rice"),
        ("Smokey J/Rice", "Smokey J/rice"),
        ("Chick In Stew", "Chick in stew"),
        ("In Stew", "in stew"),
        ("In Pepper", "in Pepper"),
        ("Ice Cream", "Ice Cream"),
    ]
    for old, new in replacements:
        s = s.replace(old, new)
    return s


def compute_adj_qty(row):
    """Recompute AdjQty if needed: half Portion -> /2, Large Portion -> *1.5, else Quantity"""
    qty = row.get("Quantity", 0)
    unit = str(row.get("Unit", "")).strip().lower() if pd.notna(row.get("Unit")) else ""
    try:
        qty = float(qty)
    except (TypeError, ValueError):
        return 0
    if "half" in unit:
        return qty / 2
    if "large" in unit:
        return qty * 1.5
    return qty


def prepare_dataframe(df, location_default="Abeokuta"):
    """Normalize columns, compute derived fields, add Location if missing."""
    # Standardize column names (handle possible variations)
    # Careful: do not map secondary columns (S-W area) over primary ones
    col_map = {}
    for c in df.columns:
        cl = str(c).strip().lower()
        if cl in ("rcpt. no.", "rcpt no"):
            col_map[c] = "Rcpt. No."
        elif cl in ("rcpt. date", "rcpt date"):
            col_map[c] = "Rcpt. Date"
        elif cl == "items":
            col_map[c] = "Items"
        elif cl == "rate":
            col_map[c] = "Rate"
        elif cl == "quantity":
            col_map[c] = "Quantity"
        elif cl == "unit":
            col_map[c] = "Unit"
        elif cl in ("net. amt.", "net amt", "net amount"):
            col_map[c] = "Net. Amt."
        elif cl == "adjqty":
            col_map[c] = "AdjQty"
        elif cl == "time" and "Time" not in col_map.values():  # primary Time only
            col_map[c] = "Time"
        elif cl == "adj_hour":
            col_map[c] = "Adj_Hour"
        elif cl == "adj date":
            col_map[c] = "Adj Date"
        elif cl == "week type":
            col_map[c] = "Week Type"
        elif cl == "month":
            col_map[c] = "Month"
        elif cl == "day":
            col_map[c] = "Day"
        elif cl == "year":
            col_map[c] = "Year"
        elif cl in ("location", "location name", "loc"):
            col_map[c] = "Location"
        # Leave secondary columns (Receipt No., Date, Time.1, etc.) untouched
    df = df.rename(columns=col_map)
    # Drop pure Unnamed empty columns
    df = df.loc[:, ~df.columns.astype(str).str.startswith("Unnamed")]

    # Clean Items
    if "Items" in df.columns:
        df["Items"] = df["Items"].apply(clean_item_name)

    # Ensure AdjQty
    if "AdjQty" not in df.columns or df["AdjQty"].isna().all():
        if "Quantity" in df.columns:
            df["AdjQty"] = df.apply(compute_adj_qty, axis=1)
        else:
            df["AdjQty"] = 0
    else:
        df["AdjQty"] = pd.to_numeric(df["AdjQty"], errors="coerce").fillna(0)

    # Ensure / correct Adj_Hour
    # Rule: times between 00:00 and 06:59 are treated as 12:00–18:59 (add 12 hours).
    # This matches the original spreadsheet logic: HOUR(...) + IF(HOUR < 7, 12, 0)
    def extract_and_adjust_hour(t):
        try:
            if pd.isna(t):
                return np.nan
            h = None
            if isinstance(t, (int, float)) and not pd.isna(t):
                h = int(t)
            elif isinstance(t, str):
                t = t.strip()
                # formats like "14:28:16", "2:05", "02:05:00", "2am", etc.
                if ":" in t:
                    parts = t.split(":")
                    h = int(parts[0])
                else:
                    # try pandas
                    h = pd.to_datetime(t).hour
            else:
                h = pd.to_datetime(t).hour

            if h is None or pd.isna(h):
                return np.nan
            h = int(h)
            # Core business rule requested by user
            if 0 <= h <= 6:
                h += 12
            return h
        except Exception:
            return np.nan

    if "Time" in df.columns:
        # Always recompute from Time so the midnight–6:59 rule is applied consistently
        df["Adj_Hour"] = df["Time"].apply(extract_and_adjust_hour)
    elif "Adj_Hour" in df.columns:
        # Fall back to existing Adj_Hour but still apply the +12 rule for 0–6
        df["Adj_Hour"] = pd.to_numeric(df["Adj_Hour"], errors="coerce")
        mask = df["Adj_Hour"].between(0, 6, inclusive="both")
        df.loc[mask, "Adj_Hour"] = df.loc[mask, "Adj_Hour"] + 12
    else:
        df["Adj_Hour"] = np.nan

    df["Adj_Hour"] = pd.to_numeric(df["Adj_Hour"], errors="coerce")

    # Ensure Month / Day / Week Type / Year from Adj Date or Rcpt. Date
    date_col = None
    if "Adj Date" in df.columns and df["Adj Date"].notna().any():
        date_col = "Adj Date"
    elif "Rcpt. Date" in df.columns:
        date_col = "Rcpt. Date"

    if date_col:
        dates = pd.to_datetime(df[date_col], errors="coerce", dayfirst=False)
        if "Month" not in df.columns or df["Month"].isna().all():
            df["Month"] = dates.dt.strftime("%b")
            # Match original style: Sept instead of Sep
            df["Month"] = df["Month"].replace({"Sep": "Sept"})
        if "Day" not in df.columns or df["Day"].isna().all():
            df["Day"] = dates.dt.strftime("%a")
        if "Week Type" not in df.columns or df["Week Type"].isna().all():
            # weekday: Mon-Fri, weekend: Sat-Sun (WEEKDAY(...,2)>5)
            df["Week Type"] = np.where(dates.dt.dayofweek >= 5, "Weekend", "Weekday")
        if "Year" not in df.columns or df["Year"].isna().all():
            df["Year"] = dates.dt.year

    # Location
    if "Location" not in df.columns:
        # Check for Unnamed columns that might hold location (rare)
        df["Location"] = location_default
    else:
        df["Location"] = df["Location"].fillna(location_default).astype(str).str.strip()

    # Normalize Week Type / Day casing
    if "Week Type" in df.columns:
        df["Week Type"] = df["Week Type"].astype(str).str.strip().str.title()
        df["Week Type"] = df["Week Type"].replace({"Weekend": "Weekend", "Weekday": "Weekday"})
    if "Day" in df.columns:
        df["Day"] = df["Day"].astype(str).str.strip().str.title()
        # Ensure 3-letter: Mon, Tue...
        day_map = {
            "Monday": "Mon", "Tuesday": "Tue", "Wednesday": "Wed",
            "Thursday": "Thu", "Friday": "Fri", "Saturday": "Sat", "Sunday": "Sun",
            "Mon": "Mon", "Tue": "Tue", "Wed": "Wed", "Thu": "Thu",
            "Fri": "Fri", "Sat": "Sat", "Sun": "Sun",
        }
        df["Day"] = df["Day"].map(lambda x: day_map.get(x, x[:3].title() if len(x) >= 3 else x))

    if "Month" in df.columns:
        df["Month"] = df["Month"].astype(str).str.strip()
        # Consistent short names
        month_map = {
            "January": "Jan", "February": "Feb", "March": "Mar", "April": "Apr",
            "May": "May", "June": "Jun", "July": "Jul", "August": "Aug",
            "September": "Sept", "September": "Sept", "Sep": "Sept", "Sept": "Sept",
            "October": "Oct", "November": "Nov", "December": "Dec",
        }
        df["Month"] = df["Month"].replace(month_map)

    return df


@st.cache_data(show_spinner="Loading and preparing data...")
def load_and_prepare(file_bytes, sheet_name=None, location_default="Abeokuta"):
    """Load Excel from bytes and prepare."""
    xl = pd.ExcelFile(BytesIO(file_bytes), engine="openpyxl")
    sheets = xl.sheet_names

    if sheet_name and sheet_name in sheets:
        df = pd.read_excel(xl, sheet_name=sheet_name, engine="openpyxl")
    else:
        # Prefer a sheet that looks like raw data (many rows)
        best = sheets[0]
        for s in sheets:
            try:
                tmp = pd.read_excel(xl, sheet_name=s, nrows=5)
                if "Items" in tmp.columns or "Rcpt. No." in tmp.columns or "Quantity" in tmp.columns:
                    best = s
                    break
            except Exception:
                continue
        df = pd.read_excel(xl, sheet_name=best, engine="openpyxl")
        sheet_name = best

    df = prepare_dataframe(df, location_default=location_default)
    return df, sheet_name, sheets


def generate_report(df, selected_locations, selected_months, day_filter, selected_days=None):
    """
    Filter data and build the product x hour matrix of summed AdjQty.
    day_filter: 'All days' | 'Weekday' | 'Weekend' | 'Specific'
    selected_days: list of Mon..Sun when Specific
    """
    data = df.copy()

    # Location filter
    if selected_locations:
        data = data[data["Location"].isin(selected_locations)]

    # Month filter (multi)
    if selected_months and "All" not in selected_months:
        data = data[data["Month"].isin(selected_months)]

    # Day / Week filter
    if day_filter == "Weekday":
        data = data[data["Week Type"] == "Weekday"]
    elif day_filter == "Weekend":
        data = data[data["Week Type"] == "Weekend"]
    elif day_filter == "Specific" and selected_days:
        data = data[data["Day"].isin(selected_days)]
    # else All days – no filter

    # Only hours 7-23
    data = data[data["Adj_Hour"].between(7, 23)]

    if data.empty:
        return pd.DataFrame(), 0

    # Pivot
    pivot = pd.pivot_table(
        data,
        values="AdjQty",
        index="Items",
        columns="Adj_Hour",
        aggfunc="sum",
        fill_value=0,
    )

    # Ensure all hour columns 7..23 exist
    for h in range(7, 24):
        if h not in pivot.columns:
            pivot[h] = 0
    pivot = pivot[[h for h in range(7, 24)]]

    # Sort products alphabetically (or keep original order if desired)
    pivot = pivot.sort_index()

    # Total column
    pivot["Total"] = pivot.sum(axis=1)

    # Grand total row
    totals = pivot.sum(axis=0)
    totals.name = "TOTAL"
    pivot = pd.concat([pivot, totals.to_frame().T])

    row_count = len(data)
    return pivot, row_count


def style_excel(wb, ws, pivot, filter_info):
    """Apply professional formatting to the report worksheet."""
    # Styles
    header_font = Font(name="Arial", bold=True, size=11)
    title_font = Font(name="Arial", bold=True, size=14)
    normal_font = Font(name="Arial", size=10)
    total_font = Font(name="Arial", bold=True, size=10)
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font_white = Font(name="Arial", bold=True, size=10, color="FFFFFF")
    total_fill = PatternFill("solid", fgColor="D9E2F3")
    alt_fill = PatternFill("solid", fgColor="F2F2F2")
    thin = Border(
        left=Side(style="thin", color="B0B0B0"),
        right=Side(style="thin", color="B0B0B0"),
        top=Side(style="thin", color="B0B0B0"),
        bottom=Side(style="thin", color="B0B0B0"),
    )
    center = Alignment(horizontal="center", vertical="center")
    left_align = Alignment(horizontal="left", vertical="center")

    # Title / filter info
    ws["A1"] = "PRODUCT HOURLY SALES REPORT (AdjQty)"
    ws["A1"].font = title_font
    ws.merge_cells("A1:S1")

    ws["A2"] = f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    ws["A2"].font = Font(name="Arial", size=9, italic=True)

    row = 3
    for k, v in filter_info.items():
        ws.cell(row=row, column=1, value=f"{k}:")
        ws.cell(row=row, column=1).font = Font(name="Arial", bold=True, size=9)
        ws.cell(row=row, column=2, value=v)
        ws.cell(row=row, column=2).font = Font(name="Arial", size=9)
        row += 1

    start_row = row + 1  # blank then header

    # Header row (hours)
    header_row = start_row
    ws.cell(row=header_row, column=1, value="Product").font = header_font_white
    ws.cell(row=header_row, column=1).fill = header_fill
    ws.cell(row=header_row, column=1).alignment = center
    ws.cell(row=header_row, column=1).border = thin

    hours = list(range(7, 24)) + ["Total"]
    for i, h in enumerate(hours, start=2):
        cell = ws.cell(row=header_row, column=i)
        if h == "Total":
            cell.value = "Total"
        else:
            cell.value = f"{h}:00"
        cell.font = header_font_white
        cell.fill = header_fill
        cell.alignment = center
        cell.border = thin

    # Data rows
    for r_idx, (product, row_data) in enumerate(pivot.iterrows()):
        excel_row = header_row + 1 + r_idx
        is_total = product == "TOTAL"

        cell = ws.cell(row=excel_row, column=1, value=product)
        cell.font = total_font if is_total else normal_font
        cell.alignment = left_align
        cell.border = thin
        if is_total:
            cell.fill = total_fill
        elif r_idx % 2 == 1:
            cell.fill = alt_fill

        for c_idx, h in enumerate(hours, start=2):
            val = row_data[h] if h != "Total" else row_data["Total"]
            cell = ws.cell(row=excel_row, column=c_idx, value=round(val, 2) if isinstance(val, (int, float)) else val)
            cell.font = total_font if is_total else normal_font
            cell.alignment = center
            cell.border = thin
            cell.number_format = "#,##0.00"
            if is_total:
                cell.fill = total_fill
            elif r_idx % 2 == 1:
                cell.fill = alt_fill

    # Column widths
    ws.column_dimensions["A"].width = 45
    for i in range(2, 20):
        ws.column_dimensions[get_column_letter(i)].width = 9

    # Freeze
    ws.freeze_panes = f"B{header_row + 1}"


def create_excel_download(pivot, filter_info):
    wb = Workbook()
    ws = wb.active
    ws.title = "Report"

    style_excel(wb, ws, pivot, filter_info)

    # Optional: raw filtered data sheet (sample or full if not too big)
    # For performance we skip full raw dump unless small

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


# --------------------------- UI ---------------------------

st.title("📊 Product Hourly Sales Report Generator")
st.markdown(
    """
Generate the **Report** sheet (AdjQty by Product × Hour) from your raw transaction data.
Filter by **Location**, **Month(s)**, and **Day of Week / Weekday / Weekend**.
Download a clean Excel file ready for use.
"""
)

# Sidebar – Data source
st.sidebar.header("1. Data Source")

uploaded = st.sidebar.file_uploader(
    "Upload raw data Excel (.xlsx)",
    type=["xlsx"],
    help="Expects columns similar to the Abeokuta sheet (Items, Quantity/Unit or AdjQty, Time or Adj_Hour, Date fields). Location can be in a 'Location' column or column P.",
)

use_sample = st.sidebar.checkbox("Use the provided Abeokuta sample data", value=uploaded is None)

location_default = st.sidebar.text_input("Default Location name (if not in file)", value="Abeokuta")

df = None
sheet_used = None

if uploaded is not None:
    file_bytes = uploaded.getvalue()
    with st.spinner("Loading uploaded file..."):
        df, sheet_used, all_sheets = load_and_prepare(file_bytes, location_default=location_default)
    st.sidebar.success(f"Loaded sheet: **{sheet_used}** ({len(df):,} rows)")
elif use_sample:
    # Try common local paths for the sample file the user may have placed next to the script
    import os
    candidates = [
        "Book1new.xlsx",
        "Abeokuta.xlsx",
        os.path.join(os.path.dirname(__file__), "Book1new.xlsx"),
        "/home/workdir/attachments/Book1new.xlsx",  # sandbox path
    ]
    loaded = False
    for path in candidates:
        if os.path.isfile(path):
            try:
                with open(path, "rb") as f:
                    file_bytes = f.read()
                df, sheet_used, all_sheets = load_and_prepare(
                    file_bytes, sheet_name="Abeokuta", location_default=location_default
                )
                st.sidebar.success(f"Loaded sample from {os.path.basename(path)} ({len(df):,} rows)")
                loaded = True
                break
            except Exception as e:
                st.sidebar.warning(f"Failed {path}: {e}")
    if not loaded:
        st.sidebar.error(
            "Sample file not found. Please upload your raw data Excel file, "
            "or place Book1new.xlsx in the same folder as this script."
        )
        st.stop()
else:
    st.info("👈 Upload a raw data Excel file or enable the sample data checkbox.")
    st.stop()

# Quick data quality
with st.expander("Data preview & quality", expanded=False):
    st.write(f"**Rows:** {len(df):,}")
    st.write(f"**Columns present:** {list(df.columns)}")
    st.write("**Sample (first 5 rows):**")
    show_cols = [c for c in ["Location", "Items", "AdjQty", "Adj_Hour", "Month", "Day", "Week Type", "Year", "Rcpt. Date"] if c in df.columns]
    st.dataframe(df[show_cols].head(), width="stretch")
    st.write("**Unique Locations:**", sorted(df["Location"].dropna().unique().tolist()))
    st.write("**Months in data:**", sorted(df["Month"].dropna().unique().tolist()))
    st.write("**Days:**", sorted(df["Day"].dropna().unique().tolist()))

# Sidebar – Filters
st.sidebar.header("2. Filters")

# Locations
all_locations = sorted(df["Location"].dropna().unique().tolist())
selected_locations = st.sidebar.multiselect(
    "Location(s)",
    options=all_locations,
    default=all_locations,
    help="Select one or more locations. Uses the Location column (or default name).",
)

# Months
all_months = sorted(
    df["Month"].dropna().unique().tolist(),
    key=lambda m: ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sept", "Oct", "Nov", "Dec"].index(m)
    if m in ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sept", "Oct", "Nov", "Dec"]
    else 99,
)
month_options = ["All"] + all_months
selected_months = st.sidebar.multiselect(
    "Month(s)",
    options=month_options,
    default=["All"],
    help="Select 'All' or one/more specific months. Multiple months are summed together.",
)

# Day filter type
day_mode = st.sidebar.radio(
    "Day filter",
    options=["All days", "Weekdays only", "Weekends only", "Specific day(s)"],
    index=0,
)

selected_days = None
if day_mode == "Specific day(s)":
    day_options = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
    selected_days = st.sidebar.multiselect("Select day(s)", options=day_options, default=["Wed"])

# Map to internal
if day_mode == "All days":
    day_filter = "All days"
elif day_mode == "Weekdays only":
    day_filter = "Weekday"
elif day_mode == "Weekends only":
    day_filter = "Weekend"
else:
    day_filter = "Specific"

# Generate
st.sidebar.header("3. Generate")
gen = st.sidebar.button("🚀 Generate Report", type="primary", use_container_width=True)

if gen or "pivot" in st.session_state:
    if gen:
        with st.spinner("Building report..."):
            # Resolve months
            months_to_use = all_months if "All" in selected_months or not selected_months else selected_months
            pivot, n_rows = generate_report(
                df,
                selected_locations=selected_locations,
                selected_months=months_to_use if "All" not in selected_months else None,
                day_filter=day_filter,
                selected_days=selected_days,
            )
            st.session_state["pivot"] = pivot
            st.session_state["n_rows"] = n_rows
            st.session_state["filter_info"] = {
                "Location(s)": ", ".join(selected_locations) if selected_locations else "All",
                "Month(s)": ", ".join(selected_months),
                "Day filter": day_mode + (f" ({', '.join(selected_days)})" if selected_days else ""),
                "Source rows used": f"{n_rows:,}",
            }

    pivot = st.session_state.get("pivot")
    n_rows = st.session_state.get("n_rows", 0)
    filter_info = st.session_state.get("filter_info", {})

    if pivot is None or pivot.empty:
        st.warning("No data matched the selected filters. Try broadening the criteria.")
    else:
        st.subheader("Report Preview")
        st.caption(f"Filters → {filter_info}")
        # Display nicely
        display_df = pivot.copy()
        # Rename hour cols for display
        display_df.columns = [f"{int(c)}:00" if isinstance(c, (int, float)) else c for c in display_df.columns]
        st.dataframe(
            display_df.style.format("{:,.1f}"),
            width="stretch",
            height=500,
        )

        # Download
        excel_buf = create_excel_download(pivot, filter_info)
        file_name = f"Sales_Report_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        st.download_button(
            label="⬇️ Download Excel Report",
            data=excel_buf,
            file_name=file_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

        st.success(f"Report ready — {len(pivot)-1} products + TOTAL row, based on {n_rows:,} transactions.")

else:
    st.info("Set your filters in the sidebar and click **Generate Report**.")

st.sidebar.markdown("---")
st.sidebar.caption(
    "Notes:\n"
    "- AdjQty uses the file value when present; otherwise recomputes from Quantity + Unit (half/large portion rules).\n"
    "- Time rule: hours 0–6 (midnight to 6:59am) automatically +12 → become 12–18 (1am→1pm, 2am→2pm, etc.).\n"
    "- Product names are auto-cleaned (extra spaces removed + consistent Title Case).\n"
    "- Location defaults to the name you set if the file has no Location column.\n"
    "- Multiple months are aggregated (summed)."
)

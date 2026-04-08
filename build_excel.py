#!/usr/bin/env python3
"""
Build Pride_Event_Orders_Final.xlsx from Squarespace order data.

Steps:
1. Fetch all orders from Squarespace Commerce API (paginated)
2. Extract custom form fields from line item customizations
3. Load the CSV export at ~/Desktop/orders__1_.csv
4. Match rows by Order ID and merge the form fields in
5. Split into three Excel tabs:
     - Parade               (line item name contains "Parade")
     - Pride Festival Food Vendor  (contains "Food Truck" or "Food Merchant")
     - Pride Festival Vendor       (everything else)
6. Style each tab: colored header + alternating row colors
7. Save to ~/Desktop/Pride_Event_Orders_Final.xlsx
"""

import os
import sys
import time
import requests
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Config
# ---------------------------------------------------------------------------
API_KEY = "964f3a70-4202-4b4f-9969-585d241692fb"
BASE_URL = "https://api.squarespace.com/1.0/commerce/orders"
CSV_PATH = os.path.expanduser("~/Desktop/orders__1_.csv")
OUTPUT_PATH = os.path.expanduser("~/Desktop/Pride_Event_Orders_Final.xlsx")

# Form field labels we want to extract from line-item customizations
FORM_FIELDS = [
    "Contact Name",
    "Organization",
    "Email",
    "Phone",
    "Organization's Mission",
    "Special Requests",
]


# ---------------------------------------------------------------------------
# Step 1 – Fetch all orders from Squarespace API
# ---------------------------------------------------------------------------

def fetch_all_orders():
    """Return a list of all order dicts from the Squarespace Commerce API."""
    headers = {
        "Authorization": f"Bearer {API_KEY}",
        "User-Agent": "squarespace-api-access/1.0",
    }
    orders = []
    params = {}
    page = 0

    while True:
        page += 1
        print(f"  Fetching page {page} …", end=" ", flush=True)
        resp = requests.get(BASE_URL, headers=headers, params=params, timeout=30)

        if resp.status_code != 200:
            print(f"\nERROR: API returned {resp.status_code}: {resp.text[:300]}")
            sys.exit(1)

        data = resp.json()
        batch = data.get("result", [])
        orders.extend(batch)
        print(f"{len(batch)} orders (total so far: {len(orders)})")

        cursor = data.get("pagination", {}).get("nextPageCursor")
        if not cursor:
            break

        params = {"cursor": cursor}
        time.sleep(0.2)   # be polite to the API

    print(f"  Total orders fetched: {len(orders)}")
    return orders


# ---------------------------------------------------------------------------
# Step 2 – Extract form fields from each order's line items
# ---------------------------------------------------------------------------

def extract_form_fields(orders):
    """
    Return a dict keyed by orderId mapping to a dict of extracted form fields.
    When the same field appears on multiple line items we keep the first
    non-empty value.
    """
    result = {}

    for order in orders:
        order_id = order.get("id", "")
        fields = {f: "" for f in FORM_FIELDS}

        for item in order.get("lineItems", []):
            for custom in item.get("customizations", []):
                label = (custom.get("label") or "").strip()
                value = (custom.get("value") or "").strip()
                # Normalise label slightly for fuzzy matching
                for field in FORM_FIELDS:
                    if label.lower() == field.lower() and not fields[field]:
                        fields[field] = value

        result[order_id] = fields

    return result


# ---------------------------------------------------------------------------
# Step 3 – Load the CSV export
# ---------------------------------------------------------------------------

def load_csv():
    if not os.path.exists(CSV_PATH):
        print(f"ERROR: CSV file not found at {CSV_PATH}")
        sys.exit(1)

    print(f"  Loading CSV: {CSV_PATH}")
    df = pd.read_csv(CSV_PATH, dtype=str).fillna("")
    print(f"  {len(df)} rows, columns: {list(df.columns)}")
    return df


# ---------------------------------------------------------------------------
# Step 4 – Merge form fields into the DataFrame
# ---------------------------------------------------------------------------

def merge_form_fields(df, form_data):
    """
    Detect the Order-ID column (tries several common names) and join the
    extracted form fields as new columns.
    """
    # Detect Order ID column
    id_col = None
    for candidate in ["Order ID", "order_id", "OrderId", "order id", "Id", "id"]:
        if candidate in df.columns:
            id_col = candidate
            break

    if id_col is None:
        # Fall back to first column
        id_col = df.columns[0]
        print(f"  WARNING: could not detect Order-ID column; using '{id_col}'")
    else:
        print(f"  Matching on column: '{id_col}'")

    for field in FORM_FIELDS:
        df[field] = df[id_col].map(
            lambda oid: form_data.get(oid, {}).get(field, "")
        )

    return df, id_col


# ---------------------------------------------------------------------------
# Step 5 – Split into three groups
# ---------------------------------------------------------------------------

def split_dataframe(df):
    """
    Returns (parade_df, food_vendor_df, vendor_df).

    Splitting is based on the 'Lineitem name' column (case-insensitive).
    Tries several common column-name variants.
    """
    name_col = None
    for candidate in [
        "Lineitem name", "lineitem_name", "Line Item Name",
        "line_item_name", "Item Name", "item_name", "Product",
    ]:
        if candidate in df.columns:
            name_col = candidate
            break

    if name_col is None:
        print("  WARNING: could not detect line-item-name column; putting all rows in 'Pride Festival Vendor'")
        return pd.DataFrame(), pd.DataFrame(), df.copy()

    print(f"  Splitting on column: '{name_col}'")
    names = df[name_col].str.lower().fillna("")

    parade_mask = names.str.contains("parade", na=False)
    food_mask   = names.str.contains("food truck|food merchant", na=False, regex=True)

    parade_df = df[parade_mask].copy()
    food_df   = df[food_mask & ~parade_mask].copy()
    vendor_df = df[~parade_mask & ~food_mask].copy()

    print(f"  Parade: {len(parade_df)}  |  Food Vendor: {len(food_df)}  |  Other Vendor: {len(vendor_df)}")
    return parade_df, food_df, vendor_df


# ---------------------------------------------------------------------------
# Step 6 + 7 – Write styled Excel workbook
# ---------------------------------------------------------------------------

# Colour palette (hex, no #)
HEADER_FILLS = {
    "Parade":                     "C00000",   # deep red
    "Pride Festival Food Vendor":  "E06C00",   # orange
    "Pride Festival Vendor":       "7030A0",   # purple
}
ROW_FILL_ODD  = "F2F2F2"   # light grey
ROW_FILL_EVEN = "FFFFFF"   # white
HEADER_FONT_COLOR = "FFFFFF"


def write_sheet(ws, df, tab_name):
    """Write a DataFrame to an openpyxl worksheet with header + alternating rows."""
    if df.empty:
        ws.append(["No data for this category"])
        return

    header_hex = HEADER_FILLS.get(tab_name, "1F497D")

    header_fill = PatternFill(fill_type="solid", fgColor=header_hex)
    header_font = Font(bold=True, color=HEADER_FONT_COLOR)

    odd_fill  = PatternFill(fill_type="solid", fgColor=ROW_FILL_ODD)
    even_fill = PatternFill(fill_type="solid", fgColor=ROW_FILL_EVEN)

    # Write header row
    headers = list(df.columns)
    ws.append(headers)
    for col_idx, _ in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Write data rows
    for row_num, (_, row_data) in enumerate(df.iterrows(), start=2):
        ws.append(list(row_data))
        fill = odd_fill if row_num % 2 == 1 else even_fill
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=row_num, column=col_idx)
            cell.fill = fill
            cell.alignment = Alignment(vertical="center", wrap_text=False)

    # Auto-fit column widths (capped)
    for col_idx, col_name in enumerate(headers, start=1):
        max_len = max(
            len(str(col_name)),
            *[len(str(val)) for val in df.iloc[:, col_idx - 1].astype(str)],
        )
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 2, 50)

    # Freeze header row
    ws.freeze_panes = "A2"


def write_workbook(parade_df, food_df, vendor_df):
    wb = Workbook()

    # Remove default sheet
    default = wb.active
    wb.remove(default)

    tabs = [
        ("Parade",                      parade_df),
        ("Pride Festival Food Vendor",  food_df),
        ("Pride Festival Vendor",       vendor_df),
    ]

    for tab_name, df in tabs:
        ws = wb.create_sheet(title=tab_name)
        write_sheet(ws, df, tab_name)
        print(f"  Tab '{tab_name}': {max(len(df), 0)} data rows written")

    wb.save(OUTPUT_PATH)
    print(f"\nSaved: {OUTPUT_PATH}")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    print("=== Step 1: Fetching orders from Squarespace API ===")
    orders = fetch_all_orders()

    print("\n=== Step 2: Extracting form fields ===")
    form_data = extract_form_fields(orders)
    total_with_data = sum(1 for v in form_data.values() if any(v.values()))
    print(f"  Orders with at least one form field: {total_with_data}")

    print("\n=== Step 3: Loading CSV ===")
    df = load_csv()

    print("\n=== Step 4: Merging form fields ===")
    df, id_col = merge_form_fields(df, form_data)

    print("\n=== Step 5: Splitting into tabs ===")
    parade_df, food_df, vendor_df = split_dataframe(df)

    print("\n=== Steps 6-7: Writing styled Excel workbook ===")
    os.makedirs(os.path.dirname(OUTPUT_PATH), exist_ok=True)
    write_workbook(parade_df, food_df, vendor_df)

    print("\nDone!")


if __name__ == "__main__":
    main()

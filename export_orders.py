#!/usr/bin/env python3
"""
Squarespace Orders Excel Export
Fetches all orders from Squarespace API, extracts Organization and Contact Name
from form fields, joins with the orders CSV, and produces a three-tab Excel file.

Tabs:
  - Parade
  - Pride Festival Vendor
  - Pride Festival Food Vendor
"""

import os
import sys
import json
import pathlib
import requests
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

API_KEY = "964f3a70-4202-4b4f-9969-585d241692fb"
BASE_URL = "https://api.squarespace.com/1.0/commerce/orders"

# Adjust this path if your CSV lives somewhere other than ~/Desktop/
DESKTOP = pathlib.Path.home() / "Desktop"

# Tab name → keywords that appear in the Squarespace product / line-item name
TAB_KEYWORDS = {
    "Parade":                   ["parade"],
    "Pride Festival Vendor":    ["vendor", "pride festival vendor"],
    "Pride Festival Food Vendor": ["food vendor", "food"],
}

# ---------------------------------------------------------------------------
# Step 1: Fetch all orders from Squarespace (handles pagination)
# ---------------------------------------------------------------------------

def fetch_all_orders(api_key: str) -> list[dict]:
    headers = {
        "Authorization": f"Bearer {api_key}",
        "User-Agent": "pride-export/1.0",
    }
    params = {"modifiedAfter": "2020-01-01T00:00:00Z"}
    orders = []
    url = BASE_URL

    print("Fetching orders from Squarespace API…")
    while url:
        resp = requests.get(url, headers=headers, params=params)
        resp.raise_for_status()
        data = resp.json()
        batch = data.get("result", [])
        orders.extend(batch)
        print(f"  fetched {len(batch)} orders (total so far: {len(orders)})")

        next_url = data.get("pagination", {}).get("nextPageUrl")
        url = next_url
        params = {}          # nextPageUrl already contains all query params

    print(f"Total orders fetched: {len(orders)}")
    return orders


# ---------------------------------------------------------------------------
# Step 2: Extract Organisation / Contact Name from each order's form fields
# ---------------------------------------------------------------------------

def extract_form_fields(orders: list[dict]) -> pd.DataFrame:
    """Return a DataFrame with columns: order_number, organization, contact_name."""
    rows = []
    for order in orders:
        order_number = order.get("orderNumber", "")

        # formSubmission is a list of {label, value} dicts
        form = order.get("formSubmission", []) or []

        org = ""
        contact = ""
        for field in form:
            label = (field.get("label") or "").strip().lower()
            value = (field.get("value") or "").strip()
            if label in ("organization", "org", "company", "organization name"):
                org = value
            elif label in ("contact name", "contact", "name", "full name"):
                contact = value

        rows.append({
            "order_number": str(order_number),
            "organization": org,
            "contact_name": contact,
            # keep full order so we can use line items for tab classification
            "_order": order,
        })
    return pd.DataFrame(rows)


# ---------------------------------------------------------------------------
# Step 3: Load the CSV from the desktop
# ---------------------------------------------------------------------------

def load_csv(desktop: pathlib.Path) -> pd.DataFrame:
    csv_files = sorted(desktop.glob("*.csv"))
    if not csv_files:
        sys.exit(
            f"\nNo CSV files found on your Desktop ({desktop}).\n"
            "Please make sure the orders CSV is saved there and try again."
        )
    if len(csv_files) == 1:
        chosen = csv_files[0]
    else:
        print("\nMultiple CSV files found on Desktop:")
        for i, f in enumerate(csv_files):
            print(f"  [{i}] {f.name}")
        idx = int(input("Enter the number of the orders CSV to use: "))
        chosen = csv_files[idx]

    print(f"Loading CSV: {chosen}")
    df = pd.read_csv(chosen, dtype=str)
    df.columns = df.columns.str.strip()
    return df


# ---------------------------------------------------------------------------
# Step 4: Merge API data into the CSV
# ---------------------------------------------------------------------------

def find_order_number_column(df: pd.DataFrame) -> str:
    """Try to detect the column that holds order numbers."""
    candidates = [c for c in df.columns if "order" in c.lower() and "num" in c.lower()]
    if candidates:
        return candidates[0]
    candidates = [c for c in df.columns if "order" in c.lower()]
    if candidates:
        return candidates[0]
    # fallback: first column
    return df.columns[0]


def merge_data(csv_df: pd.DataFrame, api_df: pd.DataFrame) -> pd.DataFrame:
    order_col = find_order_number_column(csv_df)
    print(f"Using '{order_col}' as the order number column from the CSV.")

    csv_df["_order_key"] = csv_df[order_col].astype(str).str.strip()
    api_df["_order_key"] = api_df["order_number"].astype(str).str.strip()

    merged = csv_df.merge(
        api_df[["_order_key", "organization", "contact_name", "_order"]],
        on="_order_key",
        how="left",
    )
    merged.drop(columns=["_order_key"], inplace=True)
    return merged


# ---------------------------------------------------------------------------
# Step 5: Classify rows into tabs
# ---------------------------------------------------------------------------

def classify_row(row: pd.Series, order_col: str) -> str:
    """
    Determine which tab a row belongs to based on:
      1. Line item names from the Squarespace order data
      2. Fallback: text in the CSV row itself
    """
    order_data = row.get("_order")
    line_item_names = []
    if isinstance(order_data, dict):
        for item in order_data.get("lineItems", []):
            name = (item.get("productName") or item.get("variantOptions") or "")
            if isinstance(name, list):
                name = " ".join(str(x) for x in name)
            line_item_names.append(str(name).lower())

    combined = " | ".join(line_item_names)

    # Also check every string value in the row for keyword matching
    row_text = " ".join(str(v) for v in row.values if isinstance(v, str)).lower()
    search_text = f"{combined} {row_text}"

    # Priority order matters — Food Vendor before Vendor (more specific first)
    for tab, keywords in [
        ("Pride Festival Food Vendor", TAB_KEYWORDS["Pride Festival Food Vendor"]),
        ("Pride Festival Vendor",      TAB_KEYWORDS["Pride Festival Vendor"]),
        ("Parade",                     TAB_KEYWORDS["Parade"]),
    ]:
        for kw in keywords:
            if kw in search_text:
                return tab

    return "Parade"   # default if no keyword matches


# ---------------------------------------------------------------------------
# Step 6: Write the Excel file with three formatted tabs
# ---------------------------------------------------------------------------

HEADER_FILL = PatternFill(fill_type="solid", fgColor="4F2683")   # purple
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
ALT_FILL    = PatternFill(fill_type="solid", fgColor="F2ECFF")   # light purple
THIN_BORDER = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)


def write_excel(tabs: dict[str, pd.DataFrame], output_path: pathlib.Path) -> None:
    # Write with pandas first (fast)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for tab_name, df in tabs.items():
            df.to_excel(writer, sheet_name=tab_name, index=False)

    # Re-open to apply formatting
    wb = load_workbook(output_path)
    for tab_name in tabs:
        ws = wb[tab_name]
        num_cols = ws.max_column
        num_rows = ws.max_row

        # Style header row
        for col in range(1, num_cols + 1):
            cell = ws.cell(row=1, column=col)
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = THIN_BORDER

        # Style data rows (alternating)
        for row in range(2, num_rows + 1):
            fill = ALT_FILL if row % 2 == 0 else PatternFill()
            for col in range(1, num_cols + 1):
                cell = ws.cell(row=row, column=col)
                cell.fill = fill
                cell.alignment = Alignment(vertical="center", wrap_text=False)
                cell.border = THIN_BORDER

        # Auto-fit column widths (cap at 50)
        for col in range(1, num_cols + 1):
            max_len = 0
            col_letter = get_column_letter(col)
            for row in range(1, num_rows + 1):
                val = ws.cell(row=row, column=col).value
                if val is not None:
                    max_len = max(max_len, len(str(val)))
            ws.column_dimensions[col_letter].width = min(max_len + 4, 50)

        # Freeze the header row
        ws.freeze_panes = "A2"

    wb.save(output_path)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main() -> None:
    # 1. Fetch orders
    orders = fetch_all_orders(API_KEY)

    # 2. Build API DataFrame
    api_df = extract_form_fields(orders)

    # 3. Load CSV
    csv_df = load_csv(DESKTOP)

    # 4. Merge
    merged = merge_data(csv_df, api_df)

    # 5. Classify into tabs
    order_col = find_order_number_column(csv_df)
    merged["_tab"] = merged.apply(lambda r: classify_row(r, order_col), axis=1)

    TAB_NAMES = ["Parade", "Pride Festival Vendor", "Pride Festival Food Vendor"]
    tabs: dict[str, pd.DataFrame] = {}
    for tab in TAB_NAMES:
        subset = merged[merged["_tab"] == tab].drop(columns=["_tab", "_order"], errors="ignore")
        # Move Organization and Contact Name right after the order number column
        cols = list(subset.columns)
        for extra in ["contact_name", "organization"]:
            if extra in cols:
                cols.remove(extra)
                insert_at = cols.index(order_col) + 1 if order_col in cols else 0
                cols.insert(insert_at, extra)
        subset = subset[cols]
        tabs[tab] = subset.reset_index(drop=True)
        print(f"  {tab}: {len(subset)} rows")

    # 6. Write Excel
    output_path = DESKTOP / "pride_orders_export.xlsx"
    print(f"\nWriting Excel file → {output_path}")
    write_excel(tabs, output_path)
    print("Done! File saved to your Desktop as pride_orders_export.xlsx")


if __name__ == "__main__":
    main()

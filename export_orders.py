#!/usr/bin/env python3
"""
Squarespace Orders → Excel Export
==================================
1. Fetches every order from the Squarespace Commerce API (paginated via nextPageCursor).
2. Pulls six custom fields from each order's line-item customizations:
      Contact Name, Organization, Email, Phone,
      Organization's Mission, Special Requests
3. Loads ~/Desktop/orders__1_.csv (Squarespace orders export).
4. Joins on Order ID, adds the six fields as new columns.
5. Splits rows into three tabs by Lineitem name:
      Parade                   – name contains "Parade"
      Pride Festival Food Vendor – name contains "Food Truck" or "Food Merchant"
      Pride Festival Vendor    – everything else
6. Writes a styled Excel file to ~/Desktop/Pride_Event_Orders_Final.xlsx
"""

import sys
import pathlib
import requests
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

API_KEY  = "964f3a70-4202-4b4f-9969-585d241692fb"
BASE_URL = "https://api.squarespace.com/1.0/commerce/orders"
DESKTOP  = pathlib.Path.home() / "Desktop"
CSV_PATH = DESKTOP / "orders__1_.csv"
OUT_PATH = DESKTOP / "Pride_Event_Orders_Final.xlsx"

# The six custom fields we want from line-item customizations.
# Keys are the canonical column names we'll use in the spreadsheet;
# values are lists of label variants to match (case-insensitive).
CUSTOM_FIELDS = {
    "Contact Name":          ["contact name", "contact"],
    "Organization":          ["organization", "org", "company"],
    "Email":                 ["email", "e-mail", "email address"],
    "Phone":                 ["phone", "phone number", "telephone"],
    "Organization's Mission": ["organization's mission", "organizations mission",
                               "mission", "org mission"],
    "Special Requests":      ["special requests", "special request",
                               "additional requests", "notes"],
}

TAB_ORDER = ["Parade", "Pride Festival Food Vendor", "Pride Festival Vendor"]

# Styling
HEADER_FILL  = PatternFill(fill_type="solid", fgColor="4F2683")  # pride purple
HEADER_FONT  = Font(bold=True, color="FFFFFF", size=11)
ALT_FILL     = PatternFill(fill_type="solid", fgColor="F2ECFF")  # light lavender
THIN         = Side(style="thin", color="CCCCCC")
THIN_BORDER  = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


# ---------------------------------------------------------------------------
# Step 1 – Fetch all orders (paginated via nextPageCursor)
# ---------------------------------------------------------------------------

def fetch_all_orders() -> list[dict]:
    headers = {
        "Authorization": f"Bearer {API_KEY}",
        "User-Agent":    "pride-export/1.0",
    }

    orders: list[dict] = []
    cursor: str | None = None

    print("Fetching orders from Squarespace API…")
    while True:
        params: dict = {}
        if cursor:
            params["cursor"] = cursor

        resp = requests.get(BASE_URL, headers=headers, params=params, timeout=30)
        if not resp.ok:
            sys.exit(
                f"\nSquarespace API error {resp.status_code}:\n{resp.text}\n"
                "Check that the API key is valid and has Commerce → Orders read access."
            )

        data   = resp.json()
        batch  = data.get("result", [])
        orders.extend(batch)
        print(f"  page fetched: {len(batch)} orders  (running total: {len(orders)})")

        cursor = data.get("pagination", {}).get("nextPageCursor")
        if not cursor:
            break

    print(f"Total orders fetched: {len(orders)}\n")
    return orders


# ---------------------------------------------------------------------------
# Step 2 – Extract the six custom fields from each order
# ---------------------------------------------------------------------------

def _match_label(label: str) -> str | None:
    """Return the canonical field name if label matches any variant, else None."""
    label_lc = label.strip().lower()
    for canonical, variants in CUSTOM_FIELDS.items():
        if label_lc in variants:
            return canonical
    return None


def extract_custom_fields(orders: list[dict]) -> pd.DataFrame:
    """
    Returns a DataFrame indexed by Squarespace order UUID ('id') with one
    column per custom field.  Fields are gathered from:
      1. lineItems[].customizations  (primary – line-item level)
      2. formSubmission              (fallback – order level)
    """
    rows = []
    for order in orders:
        order_id     = order.get("id", "")
        order_number = order.get("orderNumber", "")
        fields: dict[str, str] = {k: "" for k in CUSTOM_FIELDS}

        # Gather from every line item's customizations
        for item in order.get("lineItems", []):
            for cust in item.get("customizations", []) or []:
                label = cust.get("label") or cust.get("key") or ""
                value = (cust.get("value") or "").strip()
                canon = _match_label(label)
                if canon and not fields[canon]:   # first non-empty value wins
                    fields[canon] = value

        # Fallback: order-level formSubmission
        for field in order.get("formSubmission", []) or []:
            label = field.get("label") or field.get("key") or ""
            value = (field.get("value") or "").strip()
            canon = _match_label(label)
            if canon and not fields[canon]:
                fields[canon] = value

        rows.append({"_order_id": order_id, "_order_number": str(order_number), **fields})

    return pd.DataFrame(rows)


# ---------------------------------------------------------------------------
# Step 3 – Load the CSV
# ---------------------------------------------------------------------------

def load_csv() -> pd.DataFrame:
    if not CSV_PATH.exists():
        sys.exit(
            f"\nCSV not found: {CSV_PATH}\n"
            "Make sure 'orders__1_.csv' is on your Desktop and try again."
        )
    print(f"Loading CSV: {CSV_PATH}")
    df = pd.read_csv(CSV_PATH, dtype=str)
    df.columns = df.columns.str.strip()
    print(f"  {len(df)} rows, columns: {list(df.columns)}\n")
    return df


# ---------------------------------------------------------------------------
# Step 4 – Merge: join CSV with API custom fields on Order ID
# ---------------------------------------------------------------------------

def _find_col(df: pd.DataFrame, *candidates: str) -> str | None:
    """Return the first column name that (case-insensitively) matches any candidate."""
    lower_map = {c.lower(): c for c in df.columns}
    for cand in candidates:
        if cand.lower() in lower_map:
            return lower_map[cand.lower()]
    return None


def merge_data(csv_df: pd.DataFrame, api_df: pd.DataFrame) -> pd.DataFrame:
    # Detect the Order-ID column in the CSV (UUID form)
    order_id_col = _find_col(csv_df, "Order ID", "id", "order_id")
    # Detect the Order-Number column as a fallback join key
    order_num_col = _find_col(csv_df, "Order #", "Order Number", "order_number", "OrderNumber")

    if order_id_col:
        print(f"Joining on CSV column '{order_id_col}' ↔ Squarespace order id.")
        csv_df["_join"] = csv_df[order_id_col].astype(str).str.strip()
        api_df["_join"] = api_df["_order_id"].astype(str).str.strip()
    elif order_num_col:
        print(f"Order ID column not found; falling back to '{order_num_col}' ↔ order number.")
        csv_df["_join"] = csv_df[order_num_col].astype(str).str.strip()
        api_df["_join"] = api_df["_order_number"].astype(str).str.strip()
    else:
        sys.exit(
            "\nCould not find an Order ID or Order Number column in the CSV.\n"
            f"Available columns: {list(csv_df.columns)}"
        )

    merged = csv_df.merge(
        api_df[["_join"] + list(CUSTOM_FIELDS.keys())],
        on="_join",
        how="left",
    )
    merged.drop(columns=["_join"], inplace=True)

    matched = merged[list(CUSTOM_FIELDS.keys())[0]].notna().sum()
    print(f"Joined {matched} / {len(merged)} rows with API custom-field data.\n")
    return merged


# ---------------------------------------------------------------------------
# Step 5 – Classify rows into tabs based on Lineitem name
# ---------------------------------------------------------------------------

def classify_tab(lineitem_name: str) -> str:
    name_lc = str(lineitem_name).lower()
    if "parade" in name_lc:
        return "Parade"
    if "food truck" in name_lc or "food merchant" in name_lc:
        return "Pride Festival Food Vendor"
    return "Pride Festival Vendor"


def split_into_tabs(merged: pd.DataFrame) -> dict[str, pd.DataFrame]:
    lineitem_col = _find_col(merged, "Lineitem name", "lineitem_name",
                             "Line Item Name", "Line Item", "product name")
    if not lineitem_col:
        # Last resort: put everything in Vendor tab
        print("WARNING: Could not find a 'Lineitem name' column; all rows → Pride Festival Vendor")
        return {
            "Parade": pd.DataFrame(columns=merged.columns),
            "Pride Festival Food Vendor": pd.DataFrame(columns=merged.columns),
            "Pride Festival Vendor": merged.copy(),
        }

    merged["_tab"] = merged[lineitem_col].apply(classify_tab)

    tabs: dict[str, pd.DataFrame] = {}
    for tab in TAB_ORDER:
        subset = merged[merged["_tab"] == tab].drop(columns=["_tab"]).reset_index(drop=True)
        tabs[tab] = subset
        print(f"  {tab}: {len(subset)} rows")

    return tabs


# ---------------------------------------------------------------------------
# Step 6 – Reorder columns so custom fields appear near the front
# ---------------------------------------------------------------------------

def reorder_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Move the six custom fields to immediately after the order-ID/number columns."""
    custom_cols   = [c for c in CUSTOM_FIELDS if c in df.columns]
    id_like_cols  = [c for c in df.columns
                     if any(k in c.lower() for k in ("order", "id", "number", "#"))
                     and c not in custom_cols]
    other_cols    = [c for c in df.columns if c not in custom_cols and c not in id_like_cols]
    new_order     = id_like_cols + custom_cols + other_cols
    # Safety: make sure every column is present exactly once
    seen = set()
    final = []
    for c in new_order:
        if c not in seen and c in df.columns:
            final.append(c)
            seen.add(c)
    for c in df.columns:
        if c not in seen:
            final.append(c)
    return df[final]


# ---------------------------------------------------------------------------
# Step 7 – Write formatted Excel
# ---------------------------------------------------------------------------

def write_excel(tabs: dict[str, pd.DataFrame]) -> None:
    print(f"\nWriting Excel → {OUT_PATH}")

    with pd.ExcelWriter(OUT_PATH, engine="openpyxl") as writer:
        for tab_name in TAB_ORDER:
            df = reorder_columns(tabs[tab_name])
            df.to_excel(writer, sheet_name=tab_name, index=False)

    wb = load_workbook(OUT_PATH)
    for tab_name in TAB_ORDER:
        ws    = wb[tab_name]
        n_col = ws.max_column
        n_row = ws.max_row

        # ── Header row ──────────────────────────────────────────────────────
        for col in range(1, n_col + 1):
            cell = ws.cell(row=1, column=col)
            cell.fill      = HEADER_FILL
            cell.font      = HEADER_FONT
            cell.alignment = Alignment(horizontal="center", vertical="center",
                                       wrap_text=True)
            cell.border    = THIN_BORDER
        ws.row_dimensions[1].height = 28

        # ── Data rows (alternating fill) ─────────────────────────────────────
        for row in range(2, n_row + 1):
            fill = ALT_FILL if row % 2 == 0 else PatternFill()
            for col in range(1, n_col + 1):
                cell = ws.cell(row=row, column=col)
                cell.fill      = fill
                cell.alignment = Alignment(vertical="center", wrap_text=False)
                cell.border    = THIN_BORDER

        # ── Auto-fit column widths (min 10, max 55) ───────────────────────
        for col in range(1, n_col + 1):
            col_letter = get_column_letter(col)
            max_len = max(
                (len(str(ws.cell(row=r, column=col).value or "")) for r in range(1, n_row + 1)),
                default=10,
            )
            ws.column_dimensions[col_letter].width = max(10, min(max_len + 4, 55))

        # ── Freeze header row ─────────────────────────────────────────────
        ws.freeze_panes = "A2"

        # ── Auto-filter ───────────────────────────────────────────────────
        ws.auto_filter.ref = ws.dimensions

    wb.save(OUT_PATH)
    print(f"Saved: {OUT_PATH}")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main() -> None:
    orders  = fetch_all_orders()
    api_df  = extract_custom_fields(orders)
    csv_df  = load_csv()
    merged  = merge_data(csv_df, api_df)
    tabs    = split_into_tabs(merged)
    write_excel(tabs)
    print("\nDone!")


if __name__ == "__main__":
    main()

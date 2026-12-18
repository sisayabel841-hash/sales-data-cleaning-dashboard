"""Clean the raw sales workbook and export a formatted analysis-ready workbook.

Run:
    pip install pandas openpyxl
    python clean.py
"""
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent
INPUT_FILE = BASE_DIR / "Raw_Data.xlsx"
OUTPUT_FILE = BASE_DIR / "Portfolio_Clean_Data.xlsx"

# Explicit, reviewable corrections for missing or malformed source fields.
REGION_FIXES = {"TXN-104": "West", "TXN-118": "South"}
CATEGORY_FIXES = {
    "TXN-105": "Office",
    "TXN-110": "Office",
    "TXN-123": "Office",
}
CUSTOMER_FIXES = {"TXN-104": "Vertex Media Group"}


def clean_data(path: Path) -> pd.DataFrame:
    df = pd.read_excel(path, sheet_name="Before")
    df.columns = [str(c).strip() for c in df.columns]

    # Normalize whitespace and text casing.
    for col in ["Transaction_ID", "Customer_Name", "Region", "Category", "Status"]:
        df[col] = df[col].astype("string").str.strip()

    df["Transaction_ID"] = df["Transaction_ID"].str.upper()
    df["Customer_Name"] = df["Customer_Name"].str.title()
    df["Region"] = df["Region"].str.title()
    df["Category"] = df["Category"].str.title()
    df["Status"] = df["Status"].str.title()

    # Remove repeated transaction IDs. For TXN-125, the first source row
    # is retained because the duplicate has a conflicting Category value.
    df = df.drop_duplicates(subset="Transaction_ID", keep="first").copy()

    # Apply documented manual corrections.
    df["Region"] = df.apply(
        lambda r: REGION_FIXES.get(r["Transaction_ID"], r["Region"]), axis=1
    )
    df["Category"] = df.apply(
        lambda r: CATEGORY_FIXES.get(r["Transaction_ID"], r["Category"]), axis=1
    )
    df["Customer_Name"] = df.apply(
        lambda r: CUSTOMER_FIXES.get(r["Transaction_ID"], r["Customer_Name"]), axis=1
    )

    # Exclude cancelled transactions from sales performance analysis.
    df = df[df["Status"].ne("Cancelled")].copy()

    # Calculate missing sales values from quantity and unit price.
    df["Total_Sales"] = pd.to_numeric(df["Total_Sales"], errors="coerce")
    df["Units_Sold"] = pd.to_numeric(df["Units_Sold"], errors="coerce")
    df["Unit_Price"] = pd.to_numeric(df["Unit_Price"], errors="coerce")
    missing_sales = df["Total_Sales"].isna()
    df.loc[missing_sales, "Total_Sales"] = (
        df.loc[missing_sales, "Units_Sold"] * df.loc[missing_sales, "Unit_Price"]
    )

    df["Order_Date"] = pd.to_datetime(df["Order_Date"], errors="coerce")
    df = df[
        [
            "Transaction_ID", "Customer_Name", "Order_Date", "Region", "Category",
            "Units_Sold", "Unit_Price", "Total_Sales", "Status"
        ]
    ].sort_values("Order_Date").reset_index(drop=True)

    if df.isna().any().any():
        raise ValueError("Unresolved missing values remain; review the source and correction maps.")
    return df


def export_workbook(df: pd.DataFrame, output_path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Clean Data"
    ws.append(list(df.columns))

    for row in df.itertuples(index=False, name=None):
        ws.append(list(row))

    summary_row = ws.max_row + 1
    ws.cell(summary_row, 1, "Total Summary")
    ws.cell(summary_row, 6, f"=SUM(F2:F{summary_row - 1})")
    ws.cell(summary_row, 8, f"=SUM(H2:H{summary_row - 1})")

    navy = PatternFill("solid", fgColor="1E293B")
    pale = PatternFill("solid", fgColor="F8FAFC")
    slate = PatternFill("solid", fgColor="CBD5E1")
    white_bold = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
    normal = Font(name="Segoe UI", size=10, color="000000")
    bold = Font(name="Segoe UI", size=10, bold=True, color="000000")
    thin = Side(style="thin", color="E2E8F0")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for row_idx in range(1, ws.max_row + 1):
        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row_idx, col_idx)
            cell.border = border
            if row_idx == 1:
                cell.fill, cell.font = navy, white_bold
            elif row_idx == summary_row:
                cell.fill, cell.font = slate, bold
            else:
                cell.font = normal
                if row_idx % 2 == 0:
                    cell.fill = pale

            if col_idx == 3:
                cell.number_format = "m/d/yyyy"
                cell.alignment = Alignment(horizontal="center")
            elif col_idx == 6:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right")
            elif col_idx in (7, 8):
                cell.number_format = '$#,##0.00'
                cell.alignment = Alignment(horizontal="right")
            else:
                cell.alignment = Alignment(horizontal="left")

    for column in ws.columns:
        width = max(len(str(cell.value or "")) for cell in column)
        ws.column_dimensions[get_column_letter(column[0].column)].width = max(width + 3, 12)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:I{summary_row - 1}"
    wb.save(output_path)


if __name__ == "__main__":
    cleaned = clean_data(INPUT_FILE)
    export_workbook(cleaned, OUTPUT_FILE)
    print(f"Cleaned {len(cleaned)} transactions.")
    print(f"Revenue: ${cleaned['Total_Sales'].sum():,.2f}")
    print(f"Units sold: {cleaned['Units_Sold'].sum():,.0f}")
    print(f"Completed orders: {(cleaned['Status'] == 'Completed').sum()}")
    print(f"Saved: {OUTPUT_FILE}")

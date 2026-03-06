"""
excel_to_csv.py — Convert an Orders Excel file to the fixed EDI pipe-delimited format.

Output format
-------------
HD|BS|OR                                                         ← one file header
OR1|A|<Order_number>|<date>|<customer ref>|<name>|<address1>|<address2>|<suburb>|<state>|<postcode>|<country>
OR2|A|<Order_number>|<product>|<qty>|<line_number>               ← one per line item
OR4|A|<Order_number>|<notes>                                     ← one per order (if notes present)

Usage
-----
    python excel_to_csv.py "Order file.xlsx"
    python excel_to_csv.py "Order file.xlsx" --output OR_MyBatch.csv
    python excel_to_csv.py "Order file.xlsx" --sheet "Sheet1" --date-format "%d/%m/%Y"

Dependencies
------------
    pip install pandas openpyxl
"""

import argparse
import sys
from pathlib import Path

try:
    import pandas as pd
except ImportError:
    sys.exit("Missing dependency: run  pip install pandas openpyxl")


# ---------------------------------------------------------------------------
# Column mapping — keys are Excel column headers, values are used internally
# ---------------------------------------------------------------------------
COL_ORDER_NUMBER = "Order_number"
COL_DATE         = "date"
COL_CUST_REF     = "customer ref"
COL_NAME         = "name"
COL_ADDRESS1     = "address1"
COL_ADDRESS2     = "aaddress2"   # note: matches the Excel header (double 'a')
COL_SUBURB       = "suburb"
COL_STATE        = "state"
COL_POSTCODE     = "postcode"
COL_COUNTRY      = "country"
COL_PRODUCT      = "product"
COL_QTY          = "qty"
COL_LINE_NUMBER  = "line_number"
COL_NOTES        = "notes"

REQUIRED_COLUMNS = [
    COL_ORDER_NUMBER, COL_DATE, COL_CUST_REF, COL_NAME,
    COL_ADDRESS1, COL_ADDRESS2, COL_SUBURB, COL_STATE,
    COL_POSTCODE, COL_COUNTRY, COL_PRODUCT, COL_QTY,
    COL_LINE_NUMBER, COL_NOTES,
]
# ---------------------------------------------------------------------------


def load_sheet(path: Path, sheet, date_format: str) -> pd.DataFrame:
    df = pd.read_excel(path, sheet_name=sheet, dtype=str)
    df.columns = df.columns.str.strip()

    # Validate required columns
    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        sys.exit(
            f"Missing columns in sheet: {missing}\n"
            f"Found: {list(df.columns)}"
        )

    # Clean strings
    for col in df.select_dtypes(include="object").columns:
        df[col] = df[col].fillna("").str.strip()

    # Re-format dates if needed
    try:
        df[COL_DATE] = pd.to_datetime(df[COL_DATE]).dt.strftime(date_format)
    except Exception:
        pass  # leave as-is if parsing fails

    return df


def build_edi(df: pd.DataFrame) -> list[str]:
    """Convert the flat DataFrame into EDI record lines."""
    lines = ["HD|BS|OR"]

    for order_num, group in df.groupby(COL_ORDER_NUMBER, sort=False):
        # OR1 — order header (take first row; all rows share the same header data)
        first = group.iloc[0]
        or1 = "|".join([
            "OR1", "A",
            first[COL_ORDER_NUMBER],
            first[COL_DATE],
            first[COL_CUST_REF],
            first[COL_NAME],
            first[COL_ADDRESS1],
            first[COL_ADDRESS2],
            first[COL_SUBURB],
            first[COL_STATE],
            first[COL_POSTCODE],
            first[COL_COUNTRY],
        ])
        lines.append(or1)

        # OR2 — one line per product
        for _, row in group.iterrows():
            or2 = "|".join([
                "OR2", "A",
                row[COL_ORDER_NUMBER],
                row[COL_PRODUCT],
                row[COL_QTY],
                row[COL_LINE_NUMBER],
            ])
            lines.append(or2)

        # OR4 — notes (one record per order; skip if empty)
        notes = first[COL_NOTES]
        if notes:
            or4 = "|".join(["OR4", "A", first[COL_ORDER_NUMBER], notes])
            lines.append(or4)

    return lines


def convert(input_path: Path, output_path: Path, sheet, date_format: str) -> None:
    df = load_sheet(input_path, sheet, date_format)
    lines = build_edi(df)

    output_path.write_text("\n".join(lines) + "\n", encoding="utf-8")

    orders = df[COL_ORDER_NUMBER].nunique()
    items  = len(df)
    print(f"  {orders} order(s), {items} line item(s)  →  {output_path}")


def main():
    parser = argparse.ArgumentParser(
        description="Convert an Orders Excel file to the fixed EDI pipe-delimited CSV format."
    )
    parser.add_argument("input", help="Path to the Excel file (.xlsx / .xls)")
    parser.add_argument("-o", "--output",
                        help="Output CSV path (default: <input-stem>.csv)")
    parser.add_argument("-s", "--sheet", default=0,
                        help="Sheet name or 0-based index (default: first sheet)")
    parser.add_argument("--date-format", default="%d/%m/%Y",
                        help="strftime format for the date field (default: %%d/%%m/%%Y)")
    args = parser.parse_args()

    input_path = Path(args.input)
    if not input_path.exists():
        sys.exit(f"File not found: {input_path}")

    output_path = Path(args.output) if args.output else input_path.with_suffix(".csv")

    # Resolve sheet arg (numeric index or name)
    sheet = args.sheet
    try:
        sheet = int(sheet)
    except (ValueError, TypeError):
        pass

    print(f"Converting '{input_path}' (sheet={sheet!r}) ...")
    convert(input_path, output_path, sheet, args.date_format)
    print("Done.")


if __name__ == "__main__":
    main()

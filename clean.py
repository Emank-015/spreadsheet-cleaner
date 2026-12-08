"""Spreadsheet Cleaner & Report Generator.

Usage:
    python clean.py messy_orders.xlsx
    python clean.py messy_orders.csv -o report.xlsx
    python clean.py messy_orders.xlsx --dayfirst     # treat 03/04/2025 as 3 April
"""
import argparse
import re
import sys
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ----------------------------------------------------------------------------
# Settings (the "rules" of the cleaner live here so they are easy to change)
# ----------------------------------------------------------------------------
REQUIRED = ["order_id", "order_date", "customer", "product", "quantity", "unit_price"]
CRITICAL = ["order_date", "product", "quantity", "unit_price"]  # can't build a report row without these
CANONICAL = {"usb-c cable": "USB-C Cable"}  # names .title() would get wrong (acronyms, brands)

MONEY = "$#,##0.00"
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")


# ----------------------------------------------------------------------------
# 1. LOAD
# ----------------------------------------------------------------------------
def load(path: Path) -> pd.DataFrame:
    """Read everything as text so pandas doesn't guess (and silently mangle) types."""
    if path.suffix.lower() == ".csv":
        df = pd.read_csv(path, dtype=str, keep_default_na=False)
    else:
        df = pd.read_excel(path, dtype=str, keep_default_na=False)

    df.columns = [re.sub(r"\s+", "_", str(c).strip().lower()) for c in df.columns]
    missing = [c for c in REQUIRED if c not in df.columns]
    if missing:
        sys.exit(f"Missing expected columns: {missing}\nFound: {list(df.columns)}")

    # blank / whitespace-only cells -> real missing values
    return df[REQUIRED].replace(r"^\s*$", np.nan, regex=True)


# ----------------------------------------------------------------------------
# 2. CLEAN
# ----------------------------------------------------------------------------
def parse_price(x):
    """'$1,200.50' -> 1200.5, '24.99 USD' -> 24.99, '12,50' -> 12.5, junk -> NaN."""
    if pd.isna(x):
        return np.nan
    s = re.sub(r"[^\d.,\-]", "", str(x))
    if not s:
        return np.nan
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):          # 1.234,56  (European)
            s = s.replace(".", "").replace(",", ".")
        else:                                     # 1,234.56  (US)
            s = s.replace(",", "")
    elif "," in s:
        # '12,50' is a decimal comma; '1,200' is a thousands separator
        s = s.replace(",", ".") if re.search(r",\d{1,2}$", s) else s.replace(",", "")
    try:
        return float(s)
    except ValueError:
        return np.nan


def clean(raw: pd.DataFrame, dayfirst: bool):
    stats = {}
    df = raw.copy()

    # --- order IDs -----------------------------------------------------------
    before = df["order_id"]
    after = before.str.strip().str.upper()
    stats["Order IDs tidied"] = int((before.notna() & (before != after)).sum())
    df["order_id"] = after

    # --- text columns: whitespace + casing ------------------------------------
    for col, label in [("customer", "Customer names"), ("product", "Product names")]:
        before = df[col]
        spaced = before.str.replace(r"\s+", " ", regex=True).str.strip()
        after = spaced.str.lower().map(CANONICAL).fillna(spaced.str.title())
        stats[f"{label} fixed (spacing/casing)"] = int((before.notna() & (before != after)).sum())
        df[col] = after

    # --- dates ----------------------------------------------------------------
    parsed = pd.to_datetime(df["order_date"], format="mixed", dayfirst=dayfirst, errors="coerce")
    already_iso = df["order_date"].str.fullmatch(r"\d{4}-\d{2}-\d{2}", na=False)
    stats["Dates standardized"] = int((parsed.notna() & ~already_iso).sum())
    df["order_date"] = parsed

    # --- quantity -------------------------------------------------------------
    df["quantity"] = pd.to_numeric(df["quantity"].str.replace(",", "", regex=False), errors="coerce")

    # --- prices: text -> number -----------------------------------------------
    plain = df["unit_price"].str.fullmatch(r"\d+(\.\d+)?", na=False)
    price = df["unit_price"].map(parse_price)
    stats["Prices converted from text"] = int((price.notna() & ~plain).sum())
    df["unit_price"] = price

    # --- duplicates (AFTER standardizing, so ' alice ' and 'Alice' now match) --
    dup = df.duplicated(keep="first")
    stats["Duplicate rows removed"] = int(dup.sum())
    df = df[~dup]

    # --- missing values ---------------------------------------------------------
    no_customer = df["customer"].isna()
    stats["Missing customer names filled with 'Unknown'"] = int(no_customer.sum())
    df.loc[no_customer, "customer"] = "Unknown"

    bad = df[CRITICAL].isna()
    reject = bad.any(axis=1)
    rejected = raw.loc[df.index[reject]].copy()          # keep the ORIGINAL values for review
    rejected.insert(0, "excel_row", rejected.index + 2)  # +2 = header row + 1-based counting
    rejected["reason"] = [
        "Missing/invalid: " + ", ".join(c for c in CRITICAL if bad.loc[i, c]) for i in rejected.index
    ]
    df = df[~reject].copy()

    df["quantity"] = df["quantity"].round().astype(int)
    df["revenue"] = (df["quantity"] * df["unit_price"]).round(2)
    df = df.sort_values("order_date").reset_index(drop=True)
    return df, rejected, stats


# ----------------------------------------------------------------------------
# 3. SUMMARIZE
# ----------------------------------------------------------------------------
def build_summary(df: pd.DataFrame):
    agg = dict(orders=("order_id", "count"), units=("quantity", "sum"), revenue=("revenue", "sum"))
    by_product = (
        df.groupby("product").agg(**agg).round(2).sort_values("revenue", ascending=False).reset_index()
    )
    month = df["order_date"].dt.to_period("M").astype(str).rename("month")
    by_month = df.groupby(month).agg(**agg).round(2).reset_index()
    return by_product, by_month, by_product.head(5)


# ----------------------------------------------------------------------------
# 4. WRITE THE EXCEL REPORT
# ----------------------------------------------------------------------------
def style_header(ws, row, ncols):
    for j in range(1, ncols + 1):
        c = ws.cell(row, j)
        c.font, c.fill, c.alignment = HEADER_FONT, HEADER_FILL, Alignment(horizontal="center")


def autofit(ws, max_width=45):
    for col in ws.columns:
        w = max((len(str(c.value)) for c in col if c.value is not None), default=8)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(w + 3, max_width)


def write_block(ws, title, table, start_row, money_cols=()):
    """Write a titled mini-table on the Summary sheet; return the next free row."""
    ws.cell(start_row, 1, title).font = Font(bold=True, size=13)
    header_row = start_row + 1
    for j, name in enumerate(table.columns, 1):
        ws.cell(header_row, j, name)
    style_header(ws, header_row, len(table.columns))
    for i, row in enumerate(table.itertuples(index=False), header_row + 1):
        for j, val in enumerate(row, 1):
            val = val.item() if hasattr(val, "item") else val
            cell = ws.cell(i, j, val)
            if table.columns[j - 1] in money_cols:
                cell.number_format = MONEY
    return header_row + len(table) + 3


def format_data_sheet(ws):
    style_header(ws, 1, ws.max_column)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    formats = {"unit_price": MONEY, "revenue": MONEY, "order_date": "yyyy-mm-dd"}
    for col in ws.iter_cols(min_row=1):
        fmt = formats.get(col[0].value)
        if fmt:
            for c in col[1:]:
                c.number_format = fmt
    autofit(ws)


def write_report(df, rejected, stats, out: Path):
    by_product, by_month, top5 = build_summary(df)

    fixes = pd.DataFrame({"Problem fixed": list(stats), "Count": list(stats.values())})
    fixes.loc[len(fixes)] = ["TOTAL PROBLEMS FIXED", sum(stats.values())]

    headline = pd.DataFrame(
        {
            "Metric": ["Total revenue", "Valid orders", "Rows set aside (see 'Rejected Rows')", "Date range"],
            "Value": [
                f"${df['revenue'].sum():,.2f}",
                len(df),
                len(rejected),
                f"{df['order_date'].min():%Y-%m-%d} to {df['order_date'].max():%Y-%m-%d}",
            ],
        }
    )

    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        df.to_excel(xw, sheet_name="Clean Data", index=False)
        if len(rejected):
            rejected.to_excel(xw, sheet_name="Rejected Rows", index=False)

        ws = xw.book.create_sheet("Summary", 0)
        ws.cell(1, 1, "Sales Report Summary").font = Font(bold=True, size=16)
        r = 3
        r = write_block(ws, "Headline numbers", headline, r)
        r = write_block(ws, "Data problems fixed", fixes, r)
        r = write_block(ws, "Top 5 products by revenue", top5, r, money_cols=("revenue",))
        r = write_block(ws, "Totals by product", by_product, r, money_cols=("revenue",))
        r = write_block(ws, "Totals by month", by_month, r, money_cols=("revenue",))
        autofit(ws)

        for name in ("Clean Data", "Rejected Rows"):
            if name in xw.sheets:
                format_data_sheet(xw.sheets[name])


# ----------------------------------------------------------------------------
# 5. COMMAND LINE
# ----------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="Clean a messy orders file and build an Excel report.")
    ap.add_argument("input", type=Path, help="messy .xlsx or .csv file")
    ap.add_argument("-o", "--output", type=Path, help="output path (default: <input>_clean_report.xlsx)")
    ap.add_argument("--dayfirst", action="store_true", help="read 03/04/2025 as 3 April, not March 4")
    args = ap.parse_args()

    if not args.input.exists():
        sys.exit(f"File not found: {args.input}")
    out = args.output or args.input.with_name(f"{args.input.stem}_clean_report.xlsx")

    raw = load(args.input)
    df, rejected, stats = clean(raw, args.dayfirst)
    if df.empty:
        sys.exit("No valid rows left after cleaning. Check the column names and formats.")
    write_report(df, rejected, stats, out)

    print(f"Read {len(raw)} rows -> {len(df)} clean rows, {len(rejected)} set aside for review.")
    print(f"Fixed {sum(stats.values())} problems:")
    for k, v in stats.items():
        print(f"  {v:>5}  {k}")
    print(f"Report saved to: {out}")


if __name__ == "__main__":
    main()
"""
Sales Report Automation
=======================

Drop any number of monthly sales exports (Excel or CSV) into one folder and
get a single, formatted Excel report with KPIs, charts and a data-quality log.

What it does automatically:
  1. Reads every .xlsx / .xls / .csv file in the input folder
  2. Matches different column names to one standard layout
     (e.g. "Qty", "Quantity" and "units" all become `qty`)
  3. Cleans the data: trims spaces, fixes inconsistent spelling/casing,
     converts text prices like "1,250.00 EGP" to numbers, parses dates,
     removes duplicate rows, fills missing prices, flags unusable rows
  4. Builds a report workbook:
        Summary        - KPIs + monthly revenue trend chart
        By Product     - revenue, units, share + chart
        By Region      - revenue by branch + chart
        By Channel     - online / store / wholesale split + chart
        Top Customers  - best customers by revenue
        Clean Data     - the merged, cleaned dataset
        Data Quality   - every fix applied and every row excluded

Usage:
    python sales_report.py --input data/raw --output reports/sales_report.xlsx
    python sales_report.py --input "C:/Sales/2026" --currency USD --top 15
"""

from __future__ import annotations

import argparse
import re
import sys
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

# --------------------------------------------------------------------------
# 1. Column matching
# --------------------------------------------------------------------------
# Every header is normalised (lower-case, letters/digits only) and looked up
# here. To support a new client's export, just add their header names.
COLUMN_ALIASES: dict[str, list[str]] = {
    "order_id": ["orderid", "orderno", "ordernumber", "invoice", "invoiceno", "id"],
    "date":     ["date", "orderdate", "invoicedate", "saledate", "transactiondate"],
    "customer": ["customer", "customerid", "client", "clientid", "customername"],
    "product":  ["product", "productname", "item", "itemname", "sku", "description"],
    "region":   ["region", "branch", "city", "location", "store", "area"],
    "channel":  ["channel", "saleschannel", "source"],
    "qty":      ["qty", "quantity", "units", "unitssold", "pcs"],
    "price":    ["price", "unitprice", "priceperunit", "rate", "sellingprice"],
}
REQUIRED = ["date", "product", "qty", "price"]
TEXT_COLS = ["customer", "product", "region", "channel"]


def _norm(header: str) -> str:
    return re.sub(r"[^a-z0-9]", "", str(header).lower())


ALIAS_LOOKUP = {alias: canon for canon, aliases in COLUMN_ALIASES.items() for alias in aliases}


# --------------------------------------------------------------------------
# 2. Loading
# --------------------------------------------------------------------------
@dataclass
class QualityLog:
    steps: list[tuple[str, str]] = field(default_factory=list)
    excluded: list[pd.DataFrame] = field(default_factory=list)

    def add(self, step: str, detail: str) -> None:
        self.steps.append((step, detail))
        print(f"  - {step}: {detail}")

    def exclude(self, rows: pd.DataFrame, reason: str) -> None:
        if len(rows):
            self.excluded.append(rows.assign(reason=reason))


def load_folder(folder: Path, log: QualityLog) -> pd.DataFrame:
    files = sorted(
        p for p in folder.iterdir()
        if p.suffix.lower() in {".xlsx", ".xls", ".csv"} and not p.name.startswith("~$")
    )
    if not files:
        sys.exit(f"No .xlsx/.xls/.csv files found in {folder}")

    frames = []
    for path in files:
        raw = pd.read_csv(path) if path.suffix.lower() == ".csv" else pd.read_excel(path)
        mapping, unknown = {}, []
        for col in raw.columns:
            canon = ALIAS_LOOKUP.get(_norm(col))
            if canon and canon not in mapping.values():
                mapping[col] = canon
            else:
                unknown.append(str(col))
        missing = [c for c in REQUIRED if c not in mapping.values()]
        if missing:
            log.add("File skipped", f"{path.name}: missing required column(s) {missing}")
            continue
        df = raw.rename(columns=mapping)[list(mapping.values())].copy()
        df["source_file"] = path.name
        frames.append(df)
        note = f"{path.name}: {len(df)} rows"
        if unknown:
            note += f" (ignored columns: {', '.join(unknown)})"
        log.add("File read", note)

    if not frames:
        sys.exit("No usable files - check the column names (see COLUMN_ALIASES).")
    df = pd.concat(frames, ignore_index=True)
    for col in COLUMN_ALIASES:
        if col not in df.columns:
            df[col] = pd.NA
    return df


# --------------------------------------------------------------------------
# 3. Cleaning
# --------------------------------------------------------------------------
def unify_spelling(series: pd.Series) -> tuple[pd.Series, int]:
    """'  wireless mouse', 'WIRELESS MOUSE' -> 'Wireless Mouse'.

    Values that differ only in case/spacing are grouped, and each group gets
    its most common spelling - so brand names like 'USB-C Hub' stay correct.
    """
    s = series.astype("string").str.strip().str.replace(r"\s+", " ", regex=True)
    key = s.str.casefold()
    canonical = s.groupby(key).agg(lambda x: x.value_counts().idxmax())
    fixed = key.map(canonical)
    changed = int((fixed != series.astype("string")).fillna(False).sum())
    return fixed, changed


def parse_number(series: pd.Series) -> tuple[pd.Series, int]:
    """'1,250.00 EGP' -> 1250.0. Returns the parsed series and how many were text."""
    as_text = series.astype("string")
    numeric = pd.to_numeric(series, errors="coerce")
    needs_fix = numeric.isna() & as_text.notna()
    cleaned = as_text[needs_fix].str.replace(r"[^0-9.\-]", "", regex=True)
    numeric[needs_fix] = pd.to_numeric(cleaned, errors="coerce")
    return numeric.astype("float64"), int(needs_fix.sum())


def clean(df: pd.DataFrame, log: QualityLog) -> pd.DataFrame:
    df = df.copy()
    log.add("Rows loaded", f"{len(df):,}")

    for col in TEXT_COLS:
        df[col], n = unify_spelling(df[col])
        if n:
            log.add("Spelling/spacing fixed", f"{col}: {n:,} values")

    for col in ("qty", "price"):
        df[col], n = parse_number(df[col])
        if n:
            log.add("Text converted to number", f"{col}: {n:,} values")

    df["date"] = pd.to_datetime(df["date"], errors="coerce", format="mixed")

    # Exact duplicates (same order exported twice). Ignore which file it came from.
    subset = [c for c in df.columns if c != "source_file"]
    dupe_mask = df.duplicated(subset=subset, keep="first")
    log.exclude(df[dupe_mask], "Duplicate row")
    df = df[~dupe_mask]
    log.add("Duplicates removed", f"{int(dupe_mask.sum()):,}")

    # Missing price: fill with that product's median price (flagged, not hidden).
    df["price_estimated"] = df["price"].isna()
    medians = df.groupby("product")["price"].transform("median")
    df["price"] = df["price"].fillna(medians)
    log.add("Missing prices filled", f"{int(df['price_estimated'].sum()):,} "
            "(product median price; flagged in Clean Data)")

    # Rows that cannot be used at all.
    for col, reason in [("date", "Invalid/missing date"),
                        ("qty", "Missing quantity"),
                        ("price", "Missing price (no reference)")]:
        bad = df[col].isna()
        log.exclude(df[bad], reason)
        if bad.any():
            log.add("Rows excluded", f"{reason}: {int(bad.sum()):,}")
        df = df[~bad]
    neg = df["qty"] <= 0
    log.exclude(df[neg], "Zero/negative quantity")
    df = df[~neg]

    df["revenue"] = df["qty"] * df["price"]
    df["month"] = df["date"].dt.to_period("M").dt.to_timestamp()
    df = df.sort_values(["date", "order_id"]).reset_index(drop=True)
    log.add("Clean rows in report", f"{len(df):,}")
    return df


# --------------------------------------------------------------------------
# 4. Analysis
# --------------------------------------------------------------------------
def build_tables(df: pd.DataFrame, top_n: int) -> dict[str, pd.DataFrame]:
    total = df["revenue"].sum()

    def by(col: str) -> pd.DataFrame:
        t = (df.groupby(col, dropna=False)
               .agg(Revenue=("revenue", "sum"), Units=("qty", "sum"),
                    Orders=("order_id", "nunique"))
               .sort_values("Revenue", ascending=False)
               .reset_index())
        t["Share"] = t["Revenue"] / total
        return t.rename(columns={col: col.title()})

    monthly = (df.groupby("month")
                 .agg(Revenue=("revenue", "sum"), Orders=("order_id", "nunique"),
                      Units=("qty", "sum"))
                 .reset_index())
    monthly["Growth"] = monthly["Revenue"].pct_change()
    monthly["Month"] = monthly["month"].dt.strftime("%b %Y")
    monthly = monthly[["Month", "Revenue", "Orders", "Units", "Growth"]]

    customers = (df.groupby("customer")
                   .agg(Revenue=("revenue", "sum"), Orders=("order_id", "nunique"),
                        Units=("qty", "sum"), **{"Last Order": ("date", "max")})
                   .sort_values("Revenue", ascending=False)
                   .head(top_n)
                   .reset_index()
                   .rename(columns={"customer": "Customer"}))

    return {"monthly": monthly, "product": by("product"), "region": by("region"),
            "channel": by("channel"), "customers": customers}


# --------------------------------------------------------------------------
# 5. Excel output
# --------------------------------------------------------------------------
NAVY = "1F3A5F"
LIGHT = "EAF0F7"
GREY = "6B7280"
THIN = Side(style="thin", color="D1D5DB")

TITLE_FONT = Font(name="Calibri", size=18, bold=True, color=NAVY)
SUB_FONT = Font(name="Calibri", size=10, italic=True, color=GREY)
HEAD_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
HEAD_FILL = PatternFill("solid", fgColor=NAVY)
BAND_FILL = PatternFill("solid", fgColor=LIGHT)
TOTAL_FONT = Font(name="Calibri", size=11, bold=True)
CARD_FILL = PatternFill("solid", fgColor=LIGHT)


@dataclass
class Fmt:
    money: str
    int_: str = "#,##0"
    pct: str = "0.0%"
    date: str = "yyyy-mm-dd"


def sheet_title(ws: Worksheet, title: str, subtitle: str) -> None:
    ws["A1"] = title
    ws["A1"].font = TITLE_FONT
    ws["A2"] = subtitle
    ws["A2"].font = SUB_FONT
    ws.sheet_view.showGridLines = False
    # Print nicely: landscape, one page wide.
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def write_table(ws: Worksheet, df: pd.DataFrame, top: int, left: int,
                formats: dict[str, str], total_row: bool = False) -> tuple[int, int]:
    """Write a styled table. Returns (first_data_row, last_data_row)."""
    for j, name in enumerate(df.columns):
        c = ws.cell(row=top, column=left + j, value=name)
        c.font, c.fill = HEAD_FONT, HEAD_FILL
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = Border(bottom=THIN)
    for i, row in enumerate(df.itertuples(index=False), start=1):
        r = top + i
        for j, value in enumerate(row):
            if pd.isna(value):
                value = None
            elif isinstance(value, pd.Timestamp):
                value = value.to_pydatetime()
            c = ws.cell(row=r, column=left + j, value=value)
            c.number_format = formats.get(df.columns[j], "General")
            c.border = Border(bottom=THIN)
            if i % 2 == 0:
                c.fill = BAND_FILL
    first, last = top + 1, top + len(df)
    if total_row and len(df):
        r = last + 1
        ws.cell(row=r, column=left, value="Total").font = TOTAL_FONT
        for j, name in enumerate(df.columns[1:], start=1):
            if name in ("Revenue", "Units", "Orders", "Share"):
                col = get_column_letter(left + j)
                c = ws.cell(row=r, column=left + j, value=f"=SUM({col}{first}:{col}{last})")
                c.number_format = formats.get(name, "General")
                c.font = TOTAL_FONT
                c.border = Border(top=Side(style="medium", color=NAVY))
    return first, last


def autosize(ws: Worksheet, min_width: int = 10, max_width: int = 40) -> None:
    widths: dict[int, int] = {}
    for row in ws.iter_rows(min_row=3):
        for c in row:
            if c.value is not None:
                length = len(str(c.value)) if not str(c.value).startswith("=") else 12
                widths[c.column] = max(widths.get(c.column, 0), length)
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = max(min_width, min(max_width, w + 3))


def bar_chart(ws: Worksheet, title: str, cats_col: int, val_col: int,
              first: int, last: int, anchor: str, money_fmt: str,
              horizontal: bool = True) -> None:
    ch = BarChart()
    ch.type = "bar" if horizontal else "col"
    ch.title = title
    ch.style = 10
    ch.legend = None
    ch.gapWidth = 60
    ch.add_data(Reference(ws, min_col=val_col, min_row=first - 1, max_row=last), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=cats_col, min_row=first, max_row=last))
    if horizontal:
        ch.x_axis.scaling.orientation = "maxMin"  # biggest bar on top
    ch.y_axis.numFmt = money_fmt
    ch.y_axis.majorGridlines = None
    ch.series[0].graphicalProperties.solidFill = NAVY
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.height, ch.width = 8.5, 16
    ws.add_chart(ch, anchor)


def write_report(df: pd.DataFrame, tables: dict[str, pd.DataFrame], log: QualityLog,
                 out: Path, currency: str) -> None:
    fmt = Fmt(money=f'#,##0 "{currency}"')
    money_cols = {"Revenue": fmt.money, "Price": fmt.money, "Avg Price": fmt.money}
    base = {**money_cols, "Units": fmt.int_, "Orders": fmt.int_, "Share": fmt.pct,
            "Growth": fmt.pct, "Last Order": fmt.date}

    wb = Workbook()
    start, end = df["date"].min(), df["date"].max()
    period = f"{start:%d %b %Y} - {end:%d %b %Y}"
    generated = f"Generated {datetime.now():%d %b %Y %H:%M} · Period {period}"

    # ---- Summary ---------------------------------------------------------
    ws = wb.active
    ws.title = "Summary"
    sheet_title(ws, "Sales Performance Report", generated)
    revenue = df["revenue"].sum()
    orders = df["order_id"].nunique()
    kpis = [
        ("Total Revenue", revenue, fmt.money),
        ("Orders", orders, fmt.int_),
        ("Units Sold", df["qty"].sum(), fmt.int_),
        ("Avg Order Value", revenue / orders if orders else 0, fmt.money),
        ("Active Customers", df["customer"].nunique(), fmt.int_),
    ]
    for i, (label, value, nf) in enumerate(kpis):
        col = 1 + i * 2
        ws.merge_cells(start_row=4, start_column=col, end_row=4, end_column=col + 1)
        ws.merge_cells(start_row=5, start_column=col, end_row=5, end_column=col + 1)
        lab = ws.cell(row=4, column=col, value=label)
        val = ws.cell(row=5, column=col, value=float(value))
        lab.font = Font(size=10, color=GREY, bold=True)
        val.font = Font(size=16, bold=True, color=NAVY)
        val.number_format = nf
        for r in (4, 5):
            for cc in (col, col + 1):
                ws.cell(row=r, column=cc).fill = CARD_FILL
            ws.cell(row=r, column=col).alignment = Alignment(horizontal="center")
    ws.row_dimensions[5].height = 26

    ws["A7"] = "Monthly trend"
    ws["A7"].font = Font(size=13, bold=True, color=NAVY)
    first, last = write_table(ws, tables["monthly"], top=8, left=1, formats=base, total_row=True)
    # Growth total makes no sense - blank it
    ws.cell(row=last + 1, column=5, value=None)

    line = LineChart()
    line.title = "Revenue by month"
    line.style = 12
    line.legend = None
    line.add_data(Reference(ws, min_col=2, min_row=first - 1, max_row=last), titles_from_data=True)
    line.set_categories(Reference(ws, min_col=1, min_row=first, max_row=last))
    line.y_axis.numFmt = fmt.money
    line.y_axis.majorGridlines = None
    line.x_axis.delete = False
    line.y_axis.delete = False
    s = line.series[0]
    s.smooth = False  # straight segments: don't invent values between months
    s.graphicalProperties.line.solidFill = NAVY
    s.graphicalProperties.line.width = 28000
    s.marker.symbol = "circle"
    s.marker.size = 7
    s.marker.graphicalProperties.solidFill = NAVY
    line.height, line.width = 8.5, 19
    ws.add_chart(line, f"A{last + 3}")
    autosize(ws, min_width=13)

    # ---- Breakdown sheets -----------------------------------------------
    for key, title, horizontal in [("product", "By Product", True),
                                   ("region", "By Region", True),
                                   ("channel", "By Channel", False)]:
        ws = wb.create_sheet(title)
        sheet_title(ws, f"Revenue {title.lower()}", generated)
        t = tables[key]
        first, last = write_table(ws, t, top=4, left=1, formats=base, total_row=True)
        if key == "channel":
            pie = PieChart()
            pie.title = "Revenue share by channel"
            pie.add_data(Reference(ws, min_col=2, min_row=first - 1, max_row=last), titles_from_data=True)
            pie.set_categories(Reference(ws, min_col=1, min_row=first, max_row=last))
            pie.dataLabels = DataLabelList()
            pie.dataLabels.showPercent = True
            pie.dataLabels.showVal = False
            pie.dataLabels.showCatName = False
            pie.dataLabels.showSerName = False
            pie.dataLabels.showLegendKey = False
            pie.height, pie.width = 8.5, 12
            ws.add_chart(pie, "G4")
        else:
            bar_chart(ws, f"Revenue {title.lower()}", 1, 2, first, last, "G4", fmt.money, horizontal)
        autosize(ws, min_width=12)

    # ---- Top customers ---------------------------------------------------
    ws = wb.create_sheet("Top Customers")
    sheet_title(ws, f"Top {len(tables['customers'])} customers", generated)
    first, last = write_table(ws, tables["customers"], top=4, left=1, formats=base)
    bar_chart(ws, "Revenue by customer", 1, 2, first, last, "G4", fmt.money)
    autosize(ws, min_width=12)

    # ---- Clean data ------------------------------------------------------
    ws = wb.create_sheet("Clean Data")
    sheet_title(ws, "Cleaned & merged data", f"{len(df):,} rows · use the filters in row 4")
    clean_view = df[["order_id", "date", "customer", "product", "region", "channel",
                     "qty", "price", "revenue", "price_estimated", "source_file"]].rename(
        columns={"order_id": "Order ID", "date": "Date", "customer": "Customer",
                 "product": "Product", "region": "Region", "channel": "Channel",
                 "qty": "Units", "price": "Price", "revenue": "Revenue",
                 "price_estimated": "Price Estimated", "source_file": "Source File"})
    clean_view["Date"] = clean_view["Date"].dt.normalize()
    data_fmt = {**base, "Date": fmt.date}
    first, last = write_table(ws, clean_view, top=4, left=1, formats=data_fmt)
    ws.auto_filter.ref = f"A4:{get_column_letter(clean_view.shape[1])}{last}"
    ws.freeze_panes = "A5"
    autosize(ws, min_width=11)

    # ---- Data quality ----------------------------------------------------
    ws = wb.create_sheet("Data Quality")
    sheet_title(ws, "Data quality log", "Every automatic fix and every excluded row")
    log_df = pd.DataFrame(log.steps, columns=["Step", "Detail"])
    _, last = write_table(ws, log_df, top=4, left=1, formats={})
    if log.excluded:
        ex = pd.concat(log.excluded, ignore_index=True)
        ex = ex[["reason", "source_file", "order_id", "date", "product", "qty", "price"]]
        ex.columns = ["Reason", "Source File", "Order ID", "Date", "Product", "Units", "Price"]
        r = last + 3
        ws.cell(row=r - 1, column=1, value=f"Excluded rows ({len(ex)})").font = Font(
            size=13, bold=True, color=NAVY)
        write_table(ws, ex, top=r, left=1, formats={"Date": fmt.date, "Price": fmt.money})
    autosize(ws, min_width=14, max_width=60)

    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)


# --------------------------------------------------------------------------
# 6. Entry point
# --------------------------------------------------------------------------
def main() -> None:
    parser = argparse.ArgumentParser(description="Merge monthly sales files into one Excel report.")
    parser.add_argument("--input", default="data/raw", help="folder with the monthly files")
    parser.add_argument("--output", default="reports/sales_report.xlsx", help="report path")
    parser.add_argument("--currency", default="EGP", help="currency label, e.g. EGP, USD, SAR")
    parser.add_argument("--top", type=int, default=10, help="how many top customers to list")
    args = parser.parse_args()

    folder = Path(args.input)
    if not folder.is_dir():
        sys.exit(f"Input folder not found: {folder}")

    log = QualityLog()
    print(f"Reading files from {folder} ...")
    raw = load_folder(folder, log)
    print("Cleaning ...")
    df = clean(raw, log)
    if df.empty:
        sys.exit("No usable rows after cleaning - see the messages above.")
    tables = build_tables(df, args.top)
    out = Path(args.output)
    write_report(df, tables, log, out, args.currency)
    print(f"\nDone. Report saved to {out.resolve()}")


if __name__ == "__main__":
    main()

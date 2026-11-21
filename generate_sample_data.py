"""
Generate realistic, *messy* monthly sales files for demo purposes.

Real client files are rarely clean. These samples deliberately include the
problems the report tool has to handle:
  - column names that change from month to month
  - product / region names with odd casing and extra spaces
  - duplicated rows (the same order exported twice)
  - missing quantities and prices
  - prices stored as text, e.g. "1,250.00 EGP"
  - one month exported as CSV instead of Excel

Usage:
    python generate_sample_data.py            # writes to data/raw/
    python generate_sample_data.py --out my_folder
"""

import argparse
import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

PRODUCTS = {
    "Wireless Mouse": 350,
    "Mechanical Keyboard": 1450,
    "USB-C Hub": 900,
    "27in Monitor": 7800,
    "Laptop Stand": 650,
    "Noise-Cancelling Headset": 2900,
    "Webcam 1080p": 1200,
}
REGIONS = ["Cairo", "Giza", "Alexandria", "Mansoura", "Hurghada"]
CHANNELS = ["Online", "Store", "Wholesale"]
CUSTOMERS = [f"CUST-{i:03d}" for i in range(1, 61)]

# Each month's export uses slightly different headers - just like real life.
HEADER_VARIANTS = [
    {"order_id": "Order ID", "date": "Order Date", "customer": "Customer",
     "product": "Product", "region": "Region", "channel": "Channel",
     "qty": "Quantity", "price": "Unit Price"},
    {"order_id": "OrderID", "date": "Date", "customer": "Customer ID",
     "product": "Item", "region": "Branch", "channel": "Sales Channel",
     "qty": "Qty", "price": "Price"},
    {"order_id": "order_no", "date": "order_date", "customer": "client",
     "product": "product_name", "region": "city", "channel": "channel",
     "qty": "units", "price": "unit_price"},
]


def messy_text(value: str) -> str:
    """Randomly damage a text value the way humans do when typing."""
    roll = random.random()
    if roll < 0.10:
        return value.upper()
    if roll < 0.20:
        return value.lower()
    if roll < 0.30:
        return f"  {value} "
    return value


def make_month(year: int, month: int, start_id: int) -> pd.DataFrame:
    first = date(year, month, 1)
    next_month = date(year + (month == 12), month % 12 + 1, 1)
    days = (next_month - first).days

    # Seasonal growth: later months sell a bit more.
    n_orders = random.randint(140, 180) + (month - 1) * 12
    rows = []
    for i in range(n_orders):
        product = random.choices(
            list(PRODUCTS), weights=[30, 15, 18, 6, 14, 8, 12]
        )[0]
        price = round(PRODUCTS[product] * random.uniform(0.92, 1.08), 2)
        rows.append({
            "order_id": f"ORD-{start_id + i:05d}",
            "date": first + timedelta(days=random.randrange(days)),
            "customer": random.choice(CUSTOMERS),
            "product": messy_text(product),
            "region": messy_text(random.choices(REGIONS, weights=[35, 20, 22, 13, 10])[0]),
            "channel": random.choices(CHANNELS, weights=[50, 35, 15])[0],
            "qty": random.choices([1, 2, 3, 4, 5, 10], weights=[45, 25, 12, 8, 6, 4])[0],
            "price": price,
        })
    df = pd.DataFrame(rows).astype({"qty": "object", "price": "object"})

    # Problem 1: missing values
    for col in ("qty", "price"):
        df.loc[df.sample(frac=0.03).index, col] = None
    # Problem 2: prices typed as text
    idx = df[df["price"].notna()].sample(frac=0.15).index
    df.loc[idx, "price"] = [f"{p:,.2f} EGP" for p in df.loc[idx, "price"]]
    # Problem 3: duplicated rows from a double export
    dupes = df.sample(n=random.randint(4, 9))
    return pd.concat([df, dupes]).sample(frac=1).reset_index(drop=True)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--out", default="data/raw", help="output folder")
    parser.add_argument("--year", type=int, default=2026)
    parser.add_argument("--months", type=int, default=6)
    parser.add_argument("--seed", type=int, default=42)
    args = parser.parse_args()

    random.seed(args.seed)
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)

    next_id = 1
    for m in range(1, args.months + 1):
        df = make_month(args.year, m, next_id)
        next_id += len(df)
        df = df.rename(columns=HEADER_VARIANTS[(m - 1) % len(HEADER_VARIANTS)])

        stem = f"sales_{args.year}_{m:02d}"
        if m == 4:  # one month arrives as CSV
            path = out / f"{stem}.csv"
            df.to_csv(path, index=False)
        else:
            path = out / f"{stem}.xlsx"
            df.to_excel(path, index=False, sheet_name="Export")
        print(f"wrote {path}  ({len(df)} rows)")


if __name__ == "__main__":
    main()

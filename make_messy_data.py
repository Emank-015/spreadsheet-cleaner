"""Generate messy_orders.xlsx: a deliberately dirty sales file to test clean.py on.

Run:  python make_messy_data.py
"""
import random
from datetime import date, timedelta

import pandas as pd

random.seed(42)

PRICES = {
    "Wireless Mouse": 24.99,
    "USB-C Cable": 9.50,
    "Mechanical Keyboard": 89.00,
    "Laptop Stand": 45.00,
    "Webcam": 59.99,
    "Desk Lamp": 32.50,
}
CUSTOMERS = ["Alice Johnson", "Bob Smith", "Carol White", "David Lee", "Eva Brown", "Frank Moore"]


def base_order(i):
    """One clean, correct order."""
    product = random.choice(list(PRICES))
    return {
        "order_id": f"ORD-{1000 + i}",
        "order_date": date(2025, 1, 1) + timedelta(days=random.randint(0, 270)),
        "customer": random.choice(CUSTOMERS),
        "product": product,
        "quantity": random.randint(1, 10),
        "unit_price": PRICES[product],
    }


def blank_some(order):
    """Randomly knock out values (missing data)."""
    for key in ("customer", "quantity", "unit_price", "order_date"):
        if random.random() < 0.03:
            order[key] = None
    return order


def messify(order):
    """Turn a clean order into a dirty spreadsheet row."""
    row = dict(order)
    if row["order_date"] is not None:
        fmt = random.choice(["%Y-%m-%d", "%m/%d/%Y", "%d %b %Y", "%B %d, %Y"])
        row["order_date"] = row["order_date"].strftime(fmt)
    for key in ("customer", "product"):
        v = row[key]
        if v:
            row[key] = random.choice([v, v.lower(), v.upper(), f"  {v}  ", v.replace(" ", "  ")])
    p = row["unit_price"]
    if p is not None:
        row["unit_price"] = random.choice([f"{p:.2f}", f"${p:,.2f}", f"{p:.2f} USD", f" {p:.2f} "])
    if random.random() < 0.05:
        row["order_id"] = row["order_id"].lower() + " "
    return row


bases = [blank_some(base_order(i)) for i in range(300)]
rows = [messify(o) for o in bases]
# hidden duplicates: same order, but messified differently, so they only match AFTER cleaning
rows += [messify(o) for o in random.sample(bases, 25)]
random.shuffle(rows)

pd.DataFrame(rows).to_excel("messy_orders.xlsx", index=False)
print(f"Wrote messy_orders.xlsx with {len(rows)} rows")
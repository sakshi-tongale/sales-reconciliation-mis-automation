"""Creates two sample source files with deliberately injected data issues:
  data/sales_system.csv     (what the Sales/CRM system says)
  data/finance_ledger.csv   (what Finance booked)
Run:  python generate_data.py
"""
import random
from datetime import date, timedelta
from pathlib import Path

import numpy as np
import pandas as pd

random.seed(7)
np.random.seed(7)
DATA = Path(__file__).parent / "data"
DATA.mkdir(exist_ok=True)
today = date.today()

regions = ["West", "North", "South", "East"]
products = {"Laptop": 55000, "Monitor": 12000, "Keyboard": 1500, "Router": 4500, "Printer": 9000,
            "Headset": 3200, "Docking Station": 7500}
customers = ["Apex Retail", "BlueWave Logistics", "Meridian Bank", "Orion Pharma", "Zenith Auto",
             "Sunrise Foods", "Vertex Telecom", "Nimbus Cloud", "Pioneer Textiles", "Harbor Energy",
             "Lotus Hospitality", "Crest Education"]
people = ["Asha", "Kiran", "Sameer", "Divya", "Manish", "Tanvi"]

N = 500
rows = []
for i in range(1, N + 1):
    prod = random.choice(list(products))
    qty = random.randint(1, 20)
    price = round(products[prod] * random.uniform(0.95, 1.05), 2)
    rows.append(dict(
        order_id=f"ORD{i:04d}",
        order_date=(today - timedelta(days=random.randint(5, 270))).isoformat(),
        customer=random.choice(customers), region=random.choice(regions), product=prod,
        quantity=qty, unit_price=price, amount=round(qty * price, 2),
        status=random.choice(["Delivered", "Delivered", "Delivered", "Shipped", "Processing"]),
        salesperson=random.choice(people),
    ))
sales = pd.DataFrame(rows)

# ---- Finance ledger derived from clean sales, then mutated
ledger = sales[["order_id", "order_date", "customer", "amount"]].rename(
    columns={"order_date": "posting_date", "amount": "amount_booked"})
ledger["payment_status"] = [random.choice(["Paid", "Paid", "Pending", "Overdue"]) for _ in range(len(ledger))]

idx = list(ledger.index)
random.shuffle(idx)
drop_idx, mismatch_idx = idx[:15], idx[15:35]
for j in mismatch_idx:
    ledger.loc[j, "amount_booked"] = round(
        ledger.loc[j, "amount_booked"] * (1 + random.choice([-1, 1]) * random.uniform(0.05, 0.12)), 2)
ledger = ledger.drop(index=drop_idx)
extra = pd.DataFrame([dict(order_id=f"ORD9{k:03d}", posting_date=(today - timedelta(days=random.randint(5, 200))).isoformat(),
                           customer=random.choice(customers), amount_booked=round(random.uniform(5000, 90000), 2),
                           payment_status="Pending") for k in range(1, 8)])
ledger = pd.concat([ledger, extra], ignore_index=True)

# ---- Inject data-quality problems into the sales extract
pool = list(sales.index)
random.shuffle(pool)
take = lambda n: [pool.pop() for _ in range(n)]
for j in take(10):
    sales.loc[j, "region"] = None
for j in take(5):
    sales.loc[j, "customer"] = ""
for j, bad in zip(take(5), ["N/A", "31-02-2026", "not a date", "2026/13/45", ""]):
    sales.loc[j, "order_date"] = bad
for j in take(5):
    sales.loc[j, "order_date"] = (today + timedelta(days=random.randint(10, 90))).isoformat()
for j in take(4):
    sales.loc[j, "quantity"] = -abs(sales.loc[j, "quantity"])
for j in take(6):
    sales.loc[j, "amount"] = round(sales.loc[j, "amount"] * random.uniform(1.1, 1.3), 2)
dups = sales.sample(8, random_state=3)
sales = pd.concat([sales, dups], ignore_index=True)

sales.to_csv(DATA / "sales_system.csv", index=False)
ledger.to_csv(DATA / "finance_ledger.csv", index=False)
print(f"sales_system.csv: {len(sales)} rows | finance_ledger.csv: {len(ledger)} rows")

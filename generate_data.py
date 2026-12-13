"""Generate a reproducible, synthetic Indian e-commerce dataset (Olist-style schema).

Tables written to ./data: customers, orders, order_items, products, reviews.
Swap these CSVs for a real dataset (e.g. Olist from Kaggle) with the same columns
and every query in queries.sql will still run.
"""
import numpy as np
import pandas as pd
from pathlib import Path

rng = np.random.default_rng(42)
OUT = Path(__file__).parent / "data"
OUT.mkdir(exist_ok=True)

START, END = pd.Timestamp("2023-01-01"), pd.Timestamp("2024-12-20")
N_CUST = 6000

# state: (share of customers, average delivery days)
STATES = {
    "Maharashtra": (0.24, 4.0), "Karnataka": (0.14, 4.5), "Delhi": (0.14, 4.6),
    "Tamil Nadu": (0.11, 5.0), "Gujarat": (0.09, 5.0), "Telangana": (0.09, 5.2),
    "West Bengal": (0.10, 7.0), "Uttar Pradesh": (0.09, 7.4),
}
# category: (share of products, median price in INR)
CATEGORIES = {
    "Electronics": (0.16, 7500), "Fashion": (0.26, 1300), "Home & Kitchen": (0.17, 1600),
    "Beauty & Personal Care": (0.13, 650), "Books": (0.08, 350),
    "Sports & Fitness": (0.08, 1900), "Grocery": (0.12, 320),
}

# ---- customers: signups grow over time, with an Oct/Nov festive bump
months = pd.date_range(START, periods=24, freq="MS")
w = np.array([(1 + 0.05 * i) * (1.5 if m.month in (10, 11) else 1.0) for i, m in enumerate(months)])
w /= w.sum()
signup = months[rng.choice(24, N_CUST, p=w)] + pd.to_timedelta(rng.integers(0, 28, N_CUST), unit="D")
states = rng.choice(list(STATES), N_CUST, p=[v[0] for v in STATES.values()])
customers = pd.DataFrame({
    "customer_id": [f"C{i:05d}" for i in range(N_CUST)],
    "state": states,
    "signup_date": signup,
})

# ---- orders: most customers buy once; ~12% are loyal repeat buyers
loyal = rng.random(N_CUST) < 0.12
rows = []
for i, (cid, sd) in enumerate(zip(customers.customer_id, customers.signup_date)):
    n_extra = rng.poisson(4.5 if loyal[i] else 0.6)
    gap = 35 if loyal[i] else 60
    d, dates = sd, [sd]
    for _ in range(n_extra):
        d = d + pd.Timedelta(days=int(rng.exponential(gap)) + 7)
        if d > END:
            break
        dates.append(d)
    rows += [(cid, x) for x in dates if x <= END]

orders = pd.DataFrame(rows, columns=["customer_id", "order_date"]).sort_values("order_date").reset_index(drop=True)
orders.insert(0, "order_id", [f"O{i:06d}" for i in range(len(orders))])
n = len(orders)

state_of = customers.set_index("customer_id").state
mean_days = orders.customer_id.map(state_of).map({k: v[1] for k, v in STATES.items()}).values
festive = orders.order_date.dt.month.isin([10, 11]).astype(int).values  # festive-season delays
days = np.maximum(1, np.round(rng.normal(mean_days + festive, 1.6))).astype(int)
cancelled = rng.random(n) < 0.04
orders["status"] = np.where(cancelled, "cancelled", "delivered")
orders["promised_date"] = orders.order_date + pd.Timedelta(days=6)
orders["delivered_date"] = (orders.order_date + pd.to_timedelta(days, unit="D")).where(~cancelled)

# ---- products and order items
cats = rng.choice(list(CATEGORIES), 420, p=[v[0] for v in CATEGORIES.values()])
products = pd.DataFrame({
    "product_id": [f"P{i:04d}" for i in range(420)],
    "category": cats,
    "base_price": [round(CATEGORIES[c][1] * rng.lognormal(0, 0.45)) for c in cats],
})
n_items = rng.choice([1, 2, 3], n, p=[0.65, 0.25, 0.10])
oid = np.repeat(orders.order_id.values, n_items)
pid = rng.choice(products.product_id.values, len(oid))
base = products.set_index("product_id").base_price.loc[pid].values
items = pd.DataFrame({
    "order_id": oid, "product_id": pid,
    "price": np.round(base * rng.uniform(0.8, 1.0, len(oid))),
    "quantity": rng.choice([1, 2, 3], len(oid), p=[0.82, 0.14, 0.04]),
})

# ---- reviews: ~65% of delivered orders; late delivery drags scores down
d = orders[orders.status == "delivered"]
d = d[rng.random(len(d)) < 0.65]
late = (d.delivered_date > d.promised_date).values
reviews = pd.DataFrame({
    "order_id": d.order_id.values,
    "score": np.clip(np.round(rng.normal(4.4 - 1.3 * late, 0.8)), 1, 5).astype(int),
})

# ---- write CSVs (ISO dates)
for col in ["order_date", "promised_date", "delivered_date"]:
    orders[col] = orders[col].dt.strftime("%Y-%m-%d")
customers["signup_date"] = customers.signup_date.dt.strftime("%Y-%m-%d")
customers.to_csv(OUT / "customers.csv", index=False)
orders.to_csv(OUT / "orders.csv", index=False)
items.to_csv(OUT / "order_items.csv", index=False)
products.drop(columns="base_price").to_csv(OUT / "products.csv", index=False)
reviews.to_csv(OUT / "reviews.csv", index=False)
print(f"customers={len(customers):,} orders={len(orders):,} items={len(items):,} reviews={len(reviews):,}")

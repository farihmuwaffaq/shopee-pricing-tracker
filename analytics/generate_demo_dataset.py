"""Generate a larger, fully synthetic NPD demo dataset (60 days x 24 SKUs x 5 channels).

Deterministic (seed=42). Brand names are placeholders (Brand A/B/C, Product NNN).
Writes: data/npd_daily_demo.csv (wide) and data/tracking_product_demo.csv.
"""
from __future__ import annotations

import numpy as np
import pandas as pd
from pathlib import Path

SEED = 42
OUT = Path(__file__).resolve().parents[1] / "data"
OUT.mkdir(parents=True, exist_ok=True)

rng = np.random.default_rng(SEED)

CHANNELS = ["Online Shopee", "Watsons", "Guardian", "Sociolla", "GT"]
SEGMENTS = ["Serum", "Toner", "Cleanser", "Moisturizer", "Sunscreen", "Mask"]
N_SKU = 24
N_DAYS = 60
dates = pd.date_range("2025-10-01", periods=N_DAYS, freq="D")

# product registry
brands = ["Brand A", "Brand B", "Brand C"]
products = []
for i in range(N_SKU):
    seg = SEGMENTS[i % len(SEGMENTS)]
    brand = brands[i % len(brands)]
    srp = int(round(rng.uniform(45_000, 420_000), -3))
    products.append({
        "SKU": f"SKU-{100+i}", "Product Name": f"{seg} {100+i}", "Brand": brand,
        "Category": seg, "Launch Date": "2025-09-15", "Target SRP": srp,
        "Shopee Price": None, "Watsons Price": None, "Guardian Price": None,
        "Sociolla Price": None, "Status": "Tracked",
    })
tracking = pd.DataFrame(products)

# price paths: random walk per SKU+channel around a base price
rows = []
for i, p in tracking.iterrows():
    srp = p["Target SRP"]
    for ch in CHANNELS:
        base_mult = {"Online Shopee": 0.97, "Watsons": 1.04, "Guardian": 1.03, "Sociolla": 1.01, "GT": 0.95}[ch]
        base = srp * base_mult * rng.uniform(0.94, 1.08)
        noise = rng.normal(0, 0.012, N_DAYS).cumsum()
        promo = rng.choice([1.0, 0.9, 0.85], size=N_DAYS, p=[0.82, 0.12, 0.06])  # promos
        prices = np.clip(base * np.exp(noise) * promo, 5000, None).round(-2)
        # inject 2 deliberate anomalies
        if i == 3 and ch == "Watsons":
            prices[N_DAYS // 2:] = prices[N_DAYS // 2:] * 0.1   # missing-zero anomaly
        if i == 7 and ch == "Guardian":
            prices[10:14] = 0                                  # zero price days
        status = "Active" if rng.random() > 0.08 else "Inactive"
        row = {"Channel": ch, "SKU": p["SKU"], "NPD Name": p["Product Name"], "Segment": p["Category"],
               "Isi (Ml/G)": int(rng.choice([15, 30, 50, 100])), "status_sku": status}
        for d, pr in zip(dates, prices):
            row[d.strftime("%Y-%m-%d")] = int(pr)
        rows.append(row)

daily = pd.DataFrame(rows)
daily.to_csv(OUT / "npd_daily_demo.csv", index=False)

# latest prices into tracking registry
for i, p in tracking.iterrows():
    for ch in ["Shopee", "Watsons", "Guardian", "Sociolla"]:
        src = "Online Shopee" if ch == "Shopee" else ch
        sub = daily[(daily["SKU"] == p["SKU"]) & (daily["Channel"] == src)]
        if len(sub):
            last = sub.iloc[0, 6 + N_DAYS - 1]
            tracking.loc[i, f"{ch} Price"] = last

tracking.to_csv(OUT / "tracking_product_demo.csv", index=False)
print(f"Wrote {len(daily)} rows x {N_DAYS + 6} cols -> {OUT/'npd_daily_demo.csv'}")
print(f"Wrote {len(tracking)} products -> {OUT/'tracking_product_demo.csv'}")


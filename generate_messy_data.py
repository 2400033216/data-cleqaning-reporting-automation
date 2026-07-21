"""
generate_messy_data.py
----------------------
Creates a synthetic 'raw' sales dataset with realistic data-quality
problems, so the cleaning pipeline has something real to fix:
  - missing values (several columns, different rates)
  - exact duplicate rows
  - inconsistent text casing / stray whitespace
  - inconsistent date formats
  - inconsistent categorical labels (e.g. "M", "Male", "male")

Output: data/raw_sales_data.csv
"""
import os
import numpy as np
import pandas as pd

_PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
_OUT_PATH = os.path.join(_PROJECT_ROOT, "data", "raw_sales_data.csv")
os.makedirs(os.path.dirname(_OUT_PATH), exist_ok=True)

rng = np.random.default_rng(7)
n = 600

regions = ["North", "South", "East", "West"]
region_variants = {
    "North": ["North", "north", "NORTH ", " North"],
    "South": ["South", "south", "SOUTH"],
    "East": ["East", "east ", "East"],
    "West": ["West", "WEST", "west"],
}
categories = ["Electronics", "Clothing", "Home Goods", "Toys"]
genders = ["Male", "Female"]
gender_variants = {"Male": ["Male", "M", "male", "MALE"], "Female": ["Female", "F", "female"]}

dates = pd.date_range("2024-01-01", "2024-12-31", freq="D")

rows = []
for i in range(n):
    region_clean = rng.choice(regions)
    region_raw = rng.choice(region_variants[region_clean])
    gender_clean = rng.choice(genders)
    gender_raw = rng.choice(gender_variants[gender_clean])
    category = rng.choice(categories)
    date = rng.choice(dates)

    # randomly format the date differently to simulate inconsistent exports
    date_fmt = rng.choice(["iso", "us", "text"])
    if date_fmt == "iso":
        date_str = pd.Timestamp(date).strftime("%Y-%m-%d")
    elif date_fmt == "us":
        date_str = pd.Timestamp(date).strftime("%m/%d/%Y")
    else:
        date_str = pd.Timestamp(date).strftime("%d-%b-%Y")

    quantity = int(rng.integers(1, 20))
    unit_price = round(float(rng.uniform(5, 500)), 2)
    revenue = round(quantity * unit_price, 2)
    customer_id = f"CUST{rng.integers(1000, 1200):04d}"

    rows.append({
        "OrderID": f"ORD{i+1:05d}",
        "OrderDate": date_str,
        "Region": region_raw,
        "Category": category,
        "CustomerID": customer_id,
        "Gender": gender_raw,
        "Quantity": quantity,
        "UnitPrice": unit_price,
        "Revenue": revenue,
    })

df = pd.DataFrame(rows)

# --- Inject missing values ---
for col, rate in [("Region", 0.04), ("Gender", 0.06), ("UnitPrice", 0.03),
                   ("Quantity", 0.02), ("Revenue", 0.03), ("CustomerID", 0.02)]:
    mask = rng.random(len(df)) < rate
    df.loc[mask, col] = np.nan

# --- Inject duplicate rows (exact copies) ---
dup_rows = df.sample(frac=0.05, random_state=7)
df = pd.concat([df, dup_rows], ignore_index=True)

# --- Shuffle so duplicates aren't neatly grouped ---
df = df.sample(frac=1, random_state=7).reset_index(drop=True)

df.to_csv(_OUT_PATH, index=False)
print(f"Generated {len(df)} rows (with intentional issues) -> {_OUT_PATH}")
print(df.head())

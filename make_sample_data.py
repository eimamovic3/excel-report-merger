"""Creates messy example input files so the merger can be demonstrated."""

import random
from pathlib import Path

import pandas as pd

random.seed(42)
PRODUCTS = {"Coffee": 2.5, "Tea": 1.8, "Juice": 3.0, "Water": 1.0, "Sandwich": 4.5}
SHOPS = ["shop_centar", "shop_ilidza", "shop_novo_sarajevo"]

out = Path("sample_data")
out.mkdir(exist_ok=True)

for shop in SHOPS:
    rows = []
    for _ in range(60):
        product = random.choice(list(PRODUCTS))
        # Make the data a bit messy on purpose, like real client files
        name = random.choice([product, product.lower(), f" {product} "])
        rows.append({
            "Date": pd.Timestamp("2026-09-01") + pd.Timedelta(days=random.randint(0, 90)),
            "Product": name,
            "Quantity": random.randint(1, 20),
            "Unit Price": PRODUCTS[product],
        })
    df = pd.DataFrame(rows)
    df = pd.concat([df, df.head(3)])  # a few duplicate rows
    df.to_excel(out / f"{shop}.xlsx", index=False)
    print(f"Created {shop}.xlsx")

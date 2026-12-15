import random
import pandas as pd
import numpy as np

np.random.seed(42)
random.seed(42)

n_rows = 1000

cities = ["Riyadh", "Jeddah", "Dammam", "Khobar", "Abha", "Mecca", "Dubai", "Abu Dhabi"]
messy_cities = [" riyadh ", "JEDDAH", "Abu   Dhabi", "  khobar", "dammam ", "mecca", "DUBAI  "]
products = ["Laptop", "Mouse", "Keyboard", "Monitor", "Headset", "Webcam", "USB Hub", "Desk Lamp"]
categories = ["Electronics", "Accessories", "Peripherals", "Office"]
payments = ["Credit Card", "Mada", "Apple Pay", "Cash", "Bank Transfer"]
first_names = ["Ahmed", "Omar", "Sara", "Noura", "Khalid", "Faisal", "Lama", "Youssef", "Huda", "Tariq"]
last_names = ["Al-Otaibi", "Al-Harbi", "Al-Ghamdi", "Al-Qahtani", "Al-Dosari", "Al-Zahrani", "Al-Shammari", "Al-Subaie"]

rows = []
base_dates = pd.date_range("2025-01-01", "2026-12-01", freq="D")

for i in range(1, n_rows + 1):
    order_id = 1000 + i

    d = random.choice(base_dates)
    r_date = random.random()
    if r_date < 0.02:
        order_date = random.choice(["not_a_date", "TBD", "invalid"])
    elif r_date < 0.30:
        order_date = d.strftime("%Y/%m/%d")
    else:
        order_date = d.strftime("%Y-%m-%d")

    name = f"{random.choice(first_names)} {random.choice(last_names)}"
    if random.random() < 0.25:
        name = f"  {name.lower().replace(' ', '   ')}  "
    elif random.random() < 0.15:
        name = name.upper()

    city = random.choice(messy_cities) if random.random() < 0.35 else random.choice(cities)

    prod = random.choice(products)
    if random.random() < 0.2:
        prod = f" {prod.lower()} "

    cat = random.choice(categories)
    if random.random() < 0.15:
        cat = cat.upper()

    r_qty = random.random()
    if r_qty < 0.03:
        qty = np.nan
    elif r_qty < 0.05:
        qty = -random.randint(1, 5)
    elif r_qty < 0.065:
        qty = random.choice([9999, 50000, 99999])
    else:
        qty = random.randint(1, 10)

    base_price = random.choice([75, 120, 250, 450, 850, 1200, 2500, 3500])
    r_price = random.random()
    if r_price < 0.03:
        price = np.nan
    elif r_price < 0.05:
        price = f"-{base_price}"
    elif r_price < 0.50:
        price = f"${base_price:,}"
    else:
        price = str(base_price)

    disc_val = random.choice([0, 5, 10, 15, 20])
    discount = f"{disc_val}%" if random.random() < 0.6 else str(disc_val)
    if random.random() < 0.04:
        discount = np.nan

    payment = random.choice(payments)
    if random.random() < 0.2:
        payment = f" {payment.lower()}  "

    rows.append({
        "Order_ID": order_id,
        "Order_Date": order_date,
        "Customer_Name": name,
        " City ": city,
        "Product": prod,
        "Category": cat,
        "Quantity": qty,
        "Unit_Price": price,
        "Discount": discount,
        "Payment_Method": payment
    })

df_messy = pd.DataFrame(rows)

dups = df_messy.sample(n=25, random_state=42)
blank_rows = pd.DataFrame([{col: np.nan for col in df_messy.columns} for _ in range(10)])
df_messy = pd.concat([df_messy, dups, blank_rows], ignore_index=True)
df_messy = df_messy.sample(frac=1, random_state=42).reset_index(drop=True)

df_messy.to_excel("raw_data_1000.xlsx", index=False)
print(f"Created raw_data_1000.xlsx with {len(df_messy)} messy rows.")

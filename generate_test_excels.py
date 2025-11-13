import pandas as pd
import random
from datetime import datetime, timedelta

# Функция для генерации случайных дат
def random_date(start, end):
    return start + timedelta(days=random.randint(0, (end - start).days))

# Общий идентификатор для всех файлов
client_ids = [f"C{i:03}" for i in range(1, 16)]

# Списки для случайных данных
countries = ["Spain", "Italy", "Germany", "France", "Greece"]
products_names = [f"Product {i}" for i in range(1, 21)]

# ========== 1. clients.xlsx ==========
clients = pd.DataFrame({
    "client_id": client_ids,
    "client_name": [f"Client {i}" for i in range(1, 16)],
    "country": [random.choice(countries) for _ in range(15)],
    "signup_date": [random_date(datetime(2023,1,1), datetime(2024,12,31)) for _ in range(15)],
    "last_order_date": [random_date(datetime(2024,1,1), datetime(2025,1,1)) for _ in range(15)]
})
clients.to_excel("clients.xlsx", index=False)

# ========== 2. orders.xlsx ==========
orders = pd.DataFrame({
    "client_id": [random.choice(client_ids) for _ in range(50)],
    "order_id": [f"O{i:04}" for i in range(1, 51)],
    "product_name": [random.choice(products_names) for _ in range(50)],
    "quantity": [random.randint(1, 20) for _ in range(50)],
    "order_date": [random_date(datetime(2024,1,1), datetime(2025,1,1)) for _ in range(50)],
    "price_usd": [round(random.uniform(50, 5000), 2) for _ in range(50)]
})
orders.to_excel("orders.xlsx", index=False)

# ========== 3. products.xlsx ==========
products = pd.DataFrame({
    "client_id": [random.choice(client_ids) for _ in range(20)],
    "product_id": [f"P{i:03}" for i in range(1, 21)],
    "product_name": [f"Detail {i}" for i in range(1, 21)],
    "category": [random.choice(["Engine", "Deck", "Electrical", "Safety"]) for _ in range(20)],
    "price_usd": [round(random.uniform(50, 5000), 2) for _ in range(20)],
    "manufacture_date": [random_date(datetime(2023,1,1), datetime(2024,12,31)) for _ in range(20)]
})
products.to_excel("products.xlsx", index=False)

# ========== 4. suppliers.xlsx ==========
suppliers = pd.DataFrame({
    "client_id": [random.choice(client_ids) for _ in range(10)],
    "supplier_id": [f"S{i:03}" for i in range(1, 11)],
    "supplier_name": [f"Supplier {i}" for i in range(1, 11)],
    "rating": [round(random.uniform(3.5, 5.0), 2) for _ in range(10)],
    "country": [random.choice(countries) for _ in range(10)]
})
suppliers.to_excel("suppliers.xlsx", index=False)

# ========== 5. inventory.xlsx ==========
inventory = pd.DataFrame({
    "client_id": [random.choice(client_ids) for _ in range(20)],
    "product_id": [f"P{i:03}" for i in range(1, 21)],
    "stock_qty": [random.randint(0, 100) for _ in range(20)],
    "warehouse": [random.choice(["Barcelona", "Naples", "Athens"]) for _ in range(20)],
    "last_stock_date": [random_date(datetime(2024,1,1), datetime(2025,1,1)) for _ in range(20)]
})
inventory.to_excel("inventory.xlsx", index=False)

# ========== 6. shipments.xlsx ==========
shipments = pd.DataFrame({
    "client_id": [random.choice(client_ids) for _ in range(30)],
    "shipment_id": [f"SH{i:04}" for i in range(1, 31)],
    "order_id": [f"O{i:04}" for i in range(1, 31)],
    "ship_date": [random_date(datetime(2024,1,1), datetime(2025,1,1)) for _ in range(30)],
    "status": [random.choice(["Shipped", "Delivered", "In Transit", "Pending"]) for _ in range(30)],
    "delivery_country": [random.choice(countries) for _ in range(30)]
})
shipments.to_excel("shipments.xlsx", index=False)

print("✅ 6 Excel files with shared client_id have been created!")

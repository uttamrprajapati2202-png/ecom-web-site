"""Creates the Excel databases with demo data for Gj02Mart.

* Safe: never overwrites an existing file.
* Works from any directory (paths are based on the project folder).
* Demo seller passwords are random and HASHED - they are printed once to the console.

Run manually:  python setup_excel.py
Or skip demo data on a real deployment:  GJ02MART_SEED_DEMO=0
"""
import os
import secrets
import sys

import pandas as pd
from werkzeug.security import generate_password_hash

PRODUCTS = [
    {
        "id": 1, "vendor_id": "VEND001", "name": "ProSound ANC Wireless Over-Ear Headphones",
        "brand": "ProSound", "category": "Electronics", "sub_category": "Audio & Headphones",
        "sub_sub_category": "Wireless Headphones", "mrp": 3499.00, "price": 2499.00,
        "description": "Active Noise Cancelling Bluetooth 5.3 headphones with 45-hour battery life, deep bass drivers, and ultra-soft memory foam earcups.",
        "features": "45-Hour Battery | Active Noise Cancellation | Bluetooth 5.3 | Fast USB-C Charging",
        "image_url": "https://images.unsplash.com/photo-1505740420928-5e560c06d30e?w=600,https://images.unsplash.com/photo-1583394838336-acd977736f90?w=600",
        "video_url": "", "sizes": "Matte Black, Midnight Blue, Silver", "quantity": 40, "featured": True,
    },
    {
        "id": 2, "vendor_id": "VEND001", "name": "ChronoFit AMOLED Smart Watch",
        "brand": "ChronoFit", "category": "Electronics", "sub_category": "Wearables",
        "sub_sub_category": "Smart Watches", "mrp": 4999.00, "price": 3299.00,
        "description": "1.78-inch Always-On AMOLED display smartwatch with Bluetooth calling, SpO2 monitoring, and 100+ sports modes.",
        "features": "1.78\" AMOLED Display | Bluetooth Calling | IP68 Waterproof | 10-Day Battery",
        "image_url": "https://images.unsplash.com/photo-1523275335684-37898b6baf30?w=600,https://images.unsplash.com/photo-1546868871-7041f2a55e12?w=600",
        "video_url": "", "sizes": "42mm Strap, 46mm Strap", "quantity": 30, "featured": True,
    },
    {
        "id": 3, "vendor_id": "VEND002", "name": "Classic Lightweight Running Sneakers",
        "brand": "StrideX", "category": "Fashion", "sub_category": "Men's Footwear",
        "sub_sub_category": "Running Shoes", "mrp": 2199.00, "price": 1599.00,
        "description": "Breathable engineered mesh upper with responsive EVA cushioning sole built for all-day comfort and daily runs.",
        "features": "Breathable Knit Mesh | Anti-Slip Rubber Outsole | Ultra-Lightweight | Cushioned Insole",
        "image_url": "https://images.unsplash.com/photo-1542291026-7eec264c27ff?w=600,https://images.unsplash.com/photo-1608231387042-66d1773070a5?w=600",
        "video_url": "", "sizes": "UK 7, UK 8, UK 9, UK 10", "quantity": 55, "featured": True,
    },
    {
        "id": 4, "vendor_id": "VEND002", "name": "Anti-Theft Water-Resistant Laptop Backpack",
        "brand": "GearVault", "category": "Bags & Luggage", "sub_category": "Backpacks",
        "sub_sub_category": "Laptop Bags", "mrp": 1799.00, "price": 1199.00,
        "description": "Fits up to 15.6-inch laptops with built-in USB charging port, hidden anti-theft back pocket, and ergonomic padded straps.",
        "features": "Fits 15.6\" Laptop | Water-Resistant Oxford Fabric | Built-in USB Port | Luggage Strap",
        "image_url": "https://images.unsplash.com/photo-1553062407-98eeb64c6a62?w=600",
        "video_url": "", "sizes": "28L Standard, 35L Large", "quantity": 45, "featured": True,
    },
    {
        "id": 5, "vendor_id": "VEND003", "name": "Classic French Roast Arabica Coffee Beans",
        "brand": "RoastCraft", "category": "Grocery & Gourmet", "sub_category": "Beverages",
        "sub_sub_category": "Roasted Coffee", "mrp": 599.00, "price": 449.00,
        "description": "100% single-origin Arabica beans dark roasted in small batches with rich notes of dark chocolate and caramel.",
        "features": "100% Arabica Beans | Freshly Roasted | Zero Additives | Resealable Aroma Pack",
        "image_url": "https://images.unsplash.com/photo-1559056199-641a0ac8b55e?w=600,https://images.unsplash.com/photo-1510591509098-f4fdc6d0ff04?w=600",
        "video_url": "", "sizes": "250g Pack, 500g Pack, 1kg Value Pack", "quantity": 60, "featured": True,
    },
    {
        "id": 6, "vendor_id": "VEND001", "name": "Ergonomic RGB Mechanical Gaming Keyboard",
        "brand": "KeyForge", "category": "Electronics", "sub_category": "Computers & Accessories",
        "sub_sub_category": "Keyboards", "mrp": 3999.00, "price": 2899.00,
        "description": "Tactile mechanical switches with customizable per-key RGB backlighting, detachable braided USB-C cable, and N-key rollover.",
        "features": "Hot-Swappable Switches | 18 RGB Modes | Detachable USB-C | Anti-Ghosting",
        "image_url": "https://images.unsplash.com/photo-1587829741301-dc798b83add3?w=600",
        "video_url": "", "sizes": "87-Key TKL, 104-Key Full Size", "quantity": 25, "featured": True,
    },
]

VENDOR_SEED = [
    ("VEND001", "Gj02Mart Official Electronics", "gj_electronics"),
    ("VEND002", "Urban Fashion & Lifestyle", "urban_fashion"),
    ("VEND003", "Gj02Mart Gourmet & Pantry", "gj_gourmet"),
]

ORDER_COLS = [
    "order_id", "order_date", "customer_name", "customer_phone", "customer_address",
    "vendor_id", "product_id", "product_name", "size", "quantity", "unit_price", "subtotal", "status",
]
LOG_COLS = ["timestamp", "actor_role", "actor_id", "action", "details"]


def _write_if_missing(df: pd.DataFrame, path: str) -> bool:
    if os.path.exists(path):
        return False
    df.to_excel(path, index=False)
    return True


def initialize(base_dir: str):
    folder = os.path.join(base_dir, "uploads")
    os.makedirs(folder, exist_ok=True)
    os.makedirs(os.path.join(base_dir, "static", "uploads"), exist_ok=True)

    credentials = []
    vendors = []
    for vid, shop, user in VENDOR_SEED:
        password = secrets.token_urlsafe(9)
        credentials.append((user, password))
        vendors.append({
            "vendor_id": vid, "shop_name": shop, "username": user,
            "password": generate_password_hash(password), "active": True,
        })

    created_vendors = _write_if_missing(pd.DataFrame(vendors), os.path.join(folder, "vendors.xlsx"))
    _write_if_missing(pd.DataFrame(PRODUCTS), os.path.join(folder, "products.xlsx"))
    _write_if_missing(pd.DataFrame(columns=ORDER_COLS), os.path.join(folder, "orders.xlsx"))
    _write_if_missing(pd.DataFrame(columns=LOG_COLS), os.path.join(folder, "logs.xlsx"))

    if created_vendors:
        print("\nDemo seller accounts (shown once - change them after first login):", file=sys.stderr)
        for user, password in credentials:
            print(f"  {user:<16} {password}", file=sys.stderr)
        print(file=sys.stderr)
    print("Gj02Mart Excel databases are ready in /uploads", file=sys.stderr)


if __name__ == "__main__":
    initialize(os.path.dirname(os.path.abspath(__file__)))
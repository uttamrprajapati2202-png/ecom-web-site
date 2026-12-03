import os
import pandas as pd

os.makedirs('uploads', exist_ok=True)
os.makedirs(os.path.join('static', 'uploads'), exist_ok=True)

# 1. Vendors Excel
vendors_data = [
    {
        "vendor_id": "VEND001",
        "shop_name": "Vache Café Main Roastery",
        "username": "vache_main",
        "password": "vendor123",
        "active": True
    },
    {
        "vendor_id": "VEND002",
        "shop_name": "Artisan Bakery Partner",
        "username": "bakery_partner",
        "password": "bakery123",
        "active": True
    }
]
pd.DataFrame(vendors_data).to_excel(os.path.join("uploads", "vendors.xlsx"), index=False)

# 2. Products Excel
products_data = [
    {
        "id": 1,
        "vendor_id": "VEND001",
        "name": "Classic French Roast Espresso",
        "category": "Beverages",
        "sub_category": "Hot Coffee",
        "sub_sub_category": "Espresso & Shots",
        "price": 220.00,
        "description": "Rich, full-bodied espresso with notes of dark chocolate, caramel, and a smoky velvet finish.",
        "features": "100% Arabica Beans | Dark Roast | Freshly Ground | Zero Additives",
        "image_url": "https://images.unsplash.com/photo-1510591509098-f4fdc6d0ff04?w=600,https://images.unsplash.com/photo-1514432324607-a09d9b4aefdd?w=600",
        "video_url": "",
        "sizes": "Single Shot (30ml), Double Shot (60ml), 250g Beans Pack",
        "quantity": 50,
        "featured": True
    },
    {
        "id": 2,
        "vendor_id": "VEND001",
        "name": "Cold Brew Reserve",
        "category": "Beverages",
        "sub_category": "Cold Coffee",
        "sub_sub_category": "Steeped Brews",
        "price": 260.00,
        "description": "Slow steeped for 20 hours in cold filtered water for a naturally sweet, ultra-smooth coffee taste.",
        "features": "20-Hour Cold Steep | Low Acidity | High Caffeine | Served Chilled",
        "image_url": "https://images.unsplash.com/photo-1517701550927-30cf4ba1dba5?w=600,https://images.unsplash.com/photo-1461023058943-07fcbe16d735?w=600",
        "video_url": "",
        "sizes": "250ml Bottle, 500ml Bottle, 1L Carafe",
        "quantity": 35,
        "featured": True
    },
    {
        "id": 3,
        "vendor_id": "VEND002",
        "name": "Artisan Butter Croissant",
        "category": "Food & Bakery",
        "sub_category": "Viennoiserie",
        "sub_sub_category": "Butter Croissants",
        "price": 180.00,
        "description": "Golden, flaky, and baked fresh every morning using authentic French Normandy butter.",
        "features": "27 Flaky Layers | Normandy Butter | Baked Daily | Eggless Option",
        "image_url": "https://images.unsplash.com/photo-1555507036-ab1f4038808a?w=600,https://images.unsplash.com/photo-1509440159596-0249088772ff?w=600",
        "video_url": "",
        "sizes": "Regular (1 Pc), Box of 2, Box of 4",
        "quantity": 25,
        "featured": True
    },
    {
        "id": 4,
        "vendor_id": "VEND002",
        "name": "Espresso Tiramisu Cake",
        "category": "Food & Bakery",
        "sub_category": "Desserts",
        "sub_sub_category": "Italian Pastries",
        "price": 320.00,
        "description": "Layers of coffee-soaked ladyfingers and whipped mascarpone cream dusted with Dutch cocoa.",
        "features": "Authentic Mascarpone | Dutch Cocoa | Freshly Chilled",
        "image_url": "https://images.unsplash.com/photo-1571877227200-a0d98ea607e9?w=600",
        "video_url": "",
        "sizes": "Single Slice, Half Kg, 1 Kg",
        "quantity": 15,
        "featured": True
    }
]
pd.DataFrame(products_data).to_excel(os.path.join("uploads", "products.xlsx"), index=False)

# 3. Orders Excel
orders_cols = [
    'order_id', 'order_date', 'customer_name', 'customer_phone',
    'customer_address', 'vendor_id', 'product_id', 'product_name',
    'size', 'quantity', 'unit_price', 'subtotal', 'status'
]
pd.DataFrame(columns=orders_cols).to_excel(os.path.join("uploads", "orders.xlsx"), index=False)

# 4. System Logs Excel
logs_cols = ['timestamp', 'actor_role', 'actor_id', 'action', 'details']
pd.DataFrame(columns=logs_cols).to_excel(os.path.join("uploads", "logs.xlsx"), index=False)

print("All Excel files initialized successfully in /uploads!")
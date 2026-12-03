import os
import uuid
from datetime import datetime, timedelta
from functools import wraps
from flask import Flask, render_template, request, redirect, url_for, session, flash, send_file
import pandas as pd
from werkzeug.utils import secure_filename

app = Flask(__name__)
app.secret_key = "vachecafe_multivendor_production_key_2026"

# --- 1-DAY (24 HOURS) SESSION TOKEN EXPIRATION ---
app.permanent_session_lifetime = timedelta(days=1)

# Excel Database Paths
EXCEL_FOLDER = os.path.join(app.root_path, 'uploads')
PRODUCTS_EXCEL = os.path.join(EXCEL_FOLDER, 'products.xlsx')
ORDERS_EXCEL = os.path.join(EXCEL_FOLDER, 'orders.xlsx')
VENDORS_EXCEL = os.path.join(EXCEL_FOLDER, 'vendors.xlsx')
LOGS_EXCEL = os.path.join(EXCEL_FOLDER, 'logs.xlsx')
os.makedirs(EXCEL_FOLDER, exist_ok=True)

# Media Upload Folder
MEDIA_UPLOAD_FOLDER = os.path.join(app.root_path, 'static', 'uploads')
os.makedirs(MEDIA_UPLOAD_FOLDER, exist_ok=True)
ALLOWED_IMAGE_EXT = {'png', 'jpg', 'jpeg', 'gif', 'webp'}
ALLOWED_VIDEO_EXT = {'mp4', 'webm', 'mov', 'ogg'}

# Super Admin Master Credentials
SUPER_ADMIN_USER = "superadmin"
SUPER_ADMIN_PASS = "master@2026"


def is_allowed_file(filename, allowed_set):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in allowed_set


# ==================== ACTIVITY LOGGER ====================

def log_activity(actor_role, actor_id, action, details):
    """Appends every system event to uploads/logs.xlsx for Super Admin visibility."""
    try:
        cols = ['timestamp', 'actor_role', 'actor_id', 'action', 'details']
        df_logs = pd.read_excel(LOGS_EXCEL) if os.path.exists(LOGS_EXCEL) else pd.DataFrame(columns=cols)
        new_entry = {
            'timestamp': datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            'actor_role': actor_role,
            'actor_id': str(actor_id),
            'action': action,
            'details': details
        }
        df_logs = pd.concat([df_logs, pd.DataFrame([new_entry])], ignore_index=True)
        df_logs.to_excel(LOGS_EXCEL, index=False)
    except Exception as e:
        print(f"Log write error: {e}")


# ==================== EXCEL HELPERS ====================

def load_products():
    if not os.path.exists(PRODUCTS_EXCEL):
        return []
    try:
        df = pd.read_excel(PRODUCTS_EXCEL)
        df.columns = [str(c).strip().lower() for c in df.columns]
        expected_cols = [
            'id', 'vendor_id', 'name', 'category', 'sub_category',
            'sub_sub_category', 'price', 'description', 'features',
            'image_url', 'video_url', 'sizes', 'quantity', 'featured'
        ]
        for col in expected_cols:
            if col not in df.columns:
                df[col] = ""

        df['id'] = pd.to_numeric(df['id'], errors='coerce').fillna(0).astype(int)
        df['price'] = pd.to_numeric(df['price'], errors='coerce').fillna(0.0)
        df['quantity'] = pd.to_numeric(df['quantity'], errors='coerce').fillna(0).astype(int)
        df['featured'] = df['featured'].apply(lambda x: str(x).strip().lower() in ['true', '1', 'yes'])

        text_cols = [
            'vendor_id', 'name', 'category', 'sub_category', 'sub_sub_category',
            'description', 'features', 'image_url', 'video_url', 'sizes'
        ]
        for col in text_cols:
            df[col] = df[col].fillna('').astype(str).replace('nan', '')

        return df.to_dict(orient='records')
    except Exception as e:
        print(f"Error loading products.xlsx: {e}")
        return []


def save_products_df(df):
    df.to_excel(PRODUCTS_EXCEL, index=False)


def load_vendors():
    if not os.path.exists(VENDORS_EXCEL):
        return []
    try:
        df = pd.read_excel(VENDORS_EXCEL)
        df.columns = [str(c).strip().lower() for c in df.columns]
        df['active'] = df['active'].apply(lambda x: str(x).strip().lower() in ['true', '1', 'yes'])
        for col in ['vendor_id', 'shop_name', 'username', 'password']:
            df[col] = df[col].fillna('').astype(str).replace('nan', '')
        return df.to_dict(orient='records')
    except Exception as e:
        print(f"Error loading vendors.xlsx: {e}")
        return []


def load_orders():
    if not os.path.exists(ORDERS_EXCEL):
        return []
    try:
        df = pd.read_excel(ORDERS_EXCEL)
        df.columns = [str(c).strip().lower() for c in df.columns]
        df['order_id'] = pd.to_numeric(df['order_id'], errors='coerce').fillna(0).astype(int)
        df['product_id'] = pd.to_numeric(df['product_id'], errors='coerce').fillna(0).astype(int)
        df['quantity'] = pd.to_numeric(df['quantity'], errors='coerce').fillna(1).astype(int)
        df['unit_price'] = pd.to_numeric(df['unit_price'], errors='coerce').fillna(0.0)
        df['subtotal'] = pd.to_numeric(df['subtotal'], errors='coerce').fillna(0.0)
        text_cols = [
            'order_date', 'customer_name', 'customer_phone', 'customer_address',
            'vendor_id', 'product_name', 'size', 'status'
        ]
        for col in text_cols:
            if col in df.columns:
                df[col] = df[col].fillna('').astype(str).replace('nan', '')
        return df.to_dict(orient='records')
    except Exception as e:
        print(f"Error loading orders.xlsx: {e}")
        return []


def load_logs():
    if not os.path.exists(LOGS_EXCEL):
        return []
    try:
        df = pd.read_excel(LOGS_EXCEL)
        df = df.fillna('').astype(str)
        return df.iloc[::-1].to_dict(orient='records')  # Latest logs first
    except Exception as e:
        print(f"Error loading logs.xlsx: {e}")
        return []


# ==================== 24-HOUR TOKEN & ROLE SECURITY ====================

@app.before_request
def check_daily_login_expiration():
    """Enforces strict 24-hour (86,400 seconds) expiration on Admin & Vendor sessions."""
    if session.get('role') in ['super_admin', 'vendor']:
        login_ts = session.get('login_timestamp')
        if not login_ts or (datetime.now().timestamp() - float(login_ts)) > 86400:
            expired_role = session.get('role')
            session.clear()
            flash("Your 24-hour login session has expired. Please sign in again.", "warning")
            return redirect(url_for('vendor_login' if expired_role == 'vendor' else 'admin_login'))


def super_admin_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if session.get('role') != 'super_admin':
            flash("Super Admin access required.", "danger")
            return redirect(url_for('admin_login'))
        return f(*args, **kwargs)
    return decorated


def vendor_or_super_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if session.get('role') not in ['super_admin', 'vendor']:
            flash("Please log in to access the dashboard.", "warning")
            return redirect(url_for('admin_login'))
        return f(*args, **kwargs)
    return decorated


# ==================== PUBLIC STOREFRONT ROUTES ====================

@app.route('/')
def home():
    products = load_products()
    featured_products = [p for p in products if p.get('featured')][:8]
    categories = sorted(list({p['category'] for p in products if p.get('category')}))
    return render_template('home.html', featured_products=featured_products, categories=categories)


@app.route('/categories')
@app.route('/categories/<category>')
@app.route('/categories/<category>/<sub_category>')
def categories_page(category=None, sub_category=None):
    products = load_products()
    items_map = {}

    if not category:
        level = "category"
        for p in products:
            val = p.get('category', '').strip()
            if val:
                if val not in items_map:
                    first_img = p.get('image_url', '').split(',')[0].strip()
                    items_map[val] = {
                        'name': val,
                        'image': first_img or 'https://images.unsplash.com/photo-1501339847302-ac426a4a7cbb?w=500',
                        'count': 1,
                        'link': url_for('categories_page', category=val)
                    }
                else:
                    items_map[val]['count'] += 1

    elif category and not sub_category:
        level = "sub_category"
        for p in products:
            if p.get('category', '').lower() == category.lower():
                val = p.get('sub_category', '').strip() or "General"
                if val not in items_map:
                    first_img = p.get('image_url', '').split(',')[0].strip()
                    items_map[val] = {
                        'name': val,
                        'image': first_img or 'https://images.unsplash.com/photo-1501339847302-ac426a4a7cbb?w=500',
                        'count': 1,
                        'link': url_for('categories_page', category=category, sub_category=val)
                    }
                else:
                    items_map[val]['count'] += 1

    else:
        level = "sub_sub_category"
        for p in products:
            if p.get('category', '').lower() == category.lower() and (
                p.get('sub_category', '').lower() == sub_category.lower() or sub_category == "General"
            ):
                val = p.get('sub_sub_category', '').strip() or "All Items"
                if val not in items_map:
                    first_img = p.get('image_url', '').split(',')[0].strip()
                    items_map[val] = {
                        'name': val,
                        'image': first_img or 'https://images.unsplash.com/photo-1501339847302-ac426a4a7cbb?w=500',
                        'count': 1,
                        'link': url_for(
                            'product_listing',
                            category=category,
                            sub_category=sub_category,
                            sub_sub_category=val
                        )
                    }
                else:
                    items_map[val]['count'] += 1

    return render_template(
        'categories.html',
        items=list(items_map.values()),
        level=level,
        current_category=category,
        current_sub_category=sub_category
    )


@app.route('/products')
def product_listing():
    products = load_products()
    cat = request.args.get('category', '').strip()
    sub_cat = request.args.get('sub_category', '').strip()
    sub_sub_cat = request.args.get('sub_sub_category', '').strip()
    q = request.args.get('q', '').strip().lower()

    filtered = products
    if cat:
        filtered = [p for p in filtered if p.get('category', '').lower() == cat.lower()]
    if sub_cat and sub_cat != "General":
        filtered = [p for p in filtered if p.get('sub_category', '').lower() == sub_cat.lower()]
    if sub_sub_cat and sub_sub_cat != "All Items":
        filtered = [p for p in filtered if p.get('sub_sub_category', '').lower() == sub_sub_cat.lower()]
    if q:
        filtered = [
            p for p in filtered
            if q in p.get('name', '').lower()
            or q in p.get('description', '').lower()
            or q in p.get('features', '').lower()
        ]

    categories = sorted(list({p['category'] for p in products if p.get('category')}))
    return render_template(
        'products.html',
        products=filtered,
        categories=categories,
        selected_category=cat,
        selected_sub_category=sub_cat,
        selected_sub_sub_category=sub_sub_cat,
        search_query=q
    )


@app.route('/product/<int:product_id>')
def product_detail(product_id):
    products = load_products()
    vendors = {v['vendor_id']: v['shop_name'] for v in load_vendors()}
    product = next((p for p in products if p['id'] == product_id), None)

    if not product:
        flash("Product not found.", "danger")
        return redirect(url_for('product_listing'))

    raw_imgs = product.get('image_url', '').strip()
    images = [u.strip() for u in raw_imgs.replace('\n', ',').split(',') if u.strip()] or [
        'https://images.unsplash.com/photo-1510591509098-f4fdc6d0ff04?w=600'
    ]

    raw_features = product.get('features', '').strip()
    features_list = [f.strip() for f in raw_features.replace('|', ',').split(',') if f.strip()]

    raw_sizes = product.get('sizes', '').strip()
    sizes_list = [s.strip() for s in raw_sizes.split(',') if s.strip()] or ['Standard']

    product['gallery_images'] = images
    product['features_list'] = features_list
    product['sizes_list'] = sizes_list
    product['shop_name'] = vendors.get(product.get('vendor_id'), 'Vache Verified Seller')

    related = [p for p in products if p.get('category') == product.get('category') and p['id'] != product_id][:4]
    return render_template('product_detail.html', product=product, related=related)


# ==================== CART, CHECKOUT & CUSTOMER ORDER CANCELLATION ====================

@app.route('/cart')
def view_cart():
    cart = session.get('cart', {})
    products = load_products()
    product_map = {p['id']: p for p in products}

    cart_items = []
    total_amount = 0.0

    for key, qty in cart.items():
        parts = key.split('::')
        try:
            pid = int(parts[0])
        except ValueError:
            continue
        size = parts[1] if len(parts) > 1 else 'Standard'

        if pid in product_map:
            item = product_map[pid]
            subtotal = float(item['price']) * int(qty)
            total_amount += subtotal
            first_img = item.get('image_url', '').split(',')[0].strip()
            cart_items.append({
                'cart_key': key,
                'id': pid,
                'name': item['name'],
                'size': size,
                'price': float(item['price']),
                'quantity': int(qty),
                'max_stock': int(item['quantity']),
                'image': first_img or 'https://images.unsplash.com/photo-1510591509098-f4fdc6d0ff04?w=200',
                'subtotal': subtotal
            })

    lookup_phone = request.args.get('phone', '').strip()
    customer_orders = []
    if lookup_phone:
        all_orders = load_orders()
        customer_orders = [o for o in all_orders if str(o.get('customer_phone')).strip() == lookup_phone]

    return render_template(
        'cart.html',
        cart_items=cart_items,
        total_amount=total_amount,
        customer_orders=customer_orders,
        lookup_phone=lookup_phone
    )


@app.route('/cart/add/<int:product_id>', methods=['POST'])
def add_to_cart(product_id):
    products = load_products()
    product = next((p for p in products if p['id'] == product_id), None)
    if not product or product['quantity'] <= 0:
        flash("Sorry, this product is currently out of stock.", "danger")
        return redirect(request.referrer or url_for('product_listing'))

    qty = max(1, int(request.form.get('quantity', 1)))
    size = request.form.get('size', 'Standard').strip() or 'Standard'
    cart_key = f"{product_id}::{size}"

    cart = session.get('cart', {})
    new_qty = min(product['quantity'], cart.get(cart_key, 0) + qty)
    cart[cart_key] = new_qty
    session['cart'] = cart

    flash(f"Added {product['name']} ({size}) to your bag!", "success")
    return redirect(request.referrer or url_for('view_cart'))


@app.route('/cart/remove', methods=['POST'])
def remove_from_cart():
    cart_key = request.form.get('cart_key', '')
    cart = session.get('cart', {})
    cart.pop(cart_key, None)
    session['cart'] = cart
    flash("Item removed from bag.", "info")
    return redirect(url_for('view_cart'))


@app.route('/cart/clear', methods=['POST'])
def clear_cart():
    session.pop('cart', None)
    flash("Your cart has been cleared.", "info")
    return redirect(url_for('view_cart'))


@app.route('/checkout', methods=['POST'])
def checkout():
    customer_name = request.form.get('customer_name', '').strip()
    customer_phone = request.form.get('customer_phone', '').strip()
    customer_address = request.form.get('customer_address', '').strip()

    if not customer_name or not customer_phone or not customer_address:
        flash("Name, Mobile Number, and Full Delivery Address are required!", "warning")
        return redirect(url_for('view_cart'))

    cart = session.get('cart', {})
    if not cart:
        flash("Your cart is empty.", "warning")
        return redirect(url_for('view_cart'))

    try:
        df_products = pd.read_excel(PRODUCTS_EXCEL)
        df_products['id'] = pd.to_numeric(df_products['id'], errors='coerce').fillna(0).astype(int)
        df_products['quantity'] = pd.to_numeric(df_products['quantity'], errors='coerce').fillna(0).astype(int)

        cols = [
            'order_id', 'order_date', 'customer_name', 'customer_phone',
            'customer_address', 'vendor_id', 'product_id', 'product_name',
            'size', 'quantity', 'unit_price', 'subtotal', 'status'
        ]
        df_orders = pd.read_excel(ORDERS_EXCEL) if os.path.exists(ORDERS_EXCEL) else pd.DataFrame(columns=cols)
        next_order_id = int(pd.to_numeric(df_orders['order_id'], errors='coerce').max() + 1) if not df_orders.empty else 1001

        new_rows = []
        grand_total = 0.0
        order_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        for key, qty in cart.items():
            parts = key.split('::')
            pid = int(parts[0])
            size = parts[1] if len(parts) > 1 else 'Standard'
            qty = int(qty)

            match = df_products[df_products['id'] == pid]
            if match.empty:
                continue

            idx = match.index[0]
            avail_stock = int(df_products.at[idx, 'quantity'])
            if avail_stock < qty:
                flash(f"Insufficient stock for {df_products.at[idx, 'name']}. Available: {avail_stock}", "danger")
                return redirect(url_for('view_cart'))

            df_products.at[idx, 'quantity'] = avail_stock - qty

            unit_price = float(df_products.at[idx, 'price'])
            subtotal = round(unit_price * qty, 2)
            grand_total += subtotal
            v_id = str(df_products.at[idx, 'vendor_id'])

            new_rows.append({
                'order_id': next_order_id,
                'order_date': order_time,
                'customer_name': customer_name,
                'customer_phone': customer_phone,
                'customer_address': customer_address,
                'vendor_id': v_id,
                'product_id': pid,
                'product_name': str(df_products.at[idx, 'name']),
                'size': size,
                'quantity': qty,
                'unit_price': unit_price,
                'subtotal': subtotal,
                'status': 'Placed'
            })

        save_products_df(df_products)
        df_orders = pd.concat([df_orders, pd.DataFrame(new_rows)], ignore_index=True)
        df_orders.to_excel(ORDERS_EXCEL, index=False)

        log_activity("customer", customer_phone, "ORDER_PLACED", f"Order #{next_order_id} placed by {customer_name} (Total: ₹{grand_total:.2f})")
        session.pop('cart', None)

        return render_template(
            'order_success.html',
            order_id=next_order_id,
            name=customer_name,
            phone=customer_phone,
            address=customer_address,
            total=grand_total
        )
    except PermissionError:
        flash("Excel file is currently open in Microsoft Excel. Please close it and try again.", "danger")
        return redirect(url_for('view_cart'))


@app.route('/order/cancel/<int:order_id>', methods=['POST'])
def cancel_customer_order(order_id):
    phone = request.form.get('customer_phone', '').strip()
    if not os.path.exists(ORDERS_EXCEL):
        return redirect(url_for('view_cart'))

    try:
        df_orders = pd.read_excel(ORDERS_EXCEL)
        df_orders['order_id'] = pd.to_numeric(df_orders['order_id'], errors='coerce').fillna(0).astype(int)

        mask = (df_orders['order_id'] == order_id) & (df_orders['customer_phone'].astype(str).str.strip() == phone)
        matching_rows = df_orders[mask]

        if matching_rows.empty:
            flash("Order not found or mobile number did not match.", "danger")
            return redirect(url_for('view_cart', phone=phone))

        if (matching_rows['status'] == 'Cancelled').all():
            flash("This order is already cancelled.", "info")
            return redirect(url_for('view_cart', phone=phone))

        df_products = pd.read_excel(PRODUCTS_EXCEL)
        df_products['id'] = pd.to_numeric(df_products['id'], errors='coerce').fillna(0).astype(int)

        for _, row in matching_rows.iterrows():
            if row['status'] not in ['Cancelled', 'Delivered']:
                p_idx = df_products.index[df_products['id'] == int(row['product_id'])]
                if not p_idx.empty:
                    df_products.at[p_idx[0], 'quantity'] += int(row['quantity'])

        save_products_df(df_products)
        df_orders.loc[mask, 'status'] = 'Cancelled'
        df_orders.to_excel(ORDERS_EXCEL, index=False)

        log_activity("customer", phone, "ORDER_CANCELLED", f"Order #{order_id} cancelled by customer ({phone})")
        flash(f"Order #{order_id} cancelled successfully and stock restored.", "success")
    except PermissionError:
        flash("Please close open Excel files before cancelling orders.", "danger")

    return redirect(url_for('view_cart', phone=phone))


# ==================== AUTHENTICATION (FIXED VENDOR & SUPER ADMIN LOGIN) ====================

def _authenticate_user(username, password, portal_mode="any"):
    """Helper to cleanly authenticate either Super Admin or Vendor without session leakage."""
    # Check Super Admin (only allowed on main /admin/login portal)
    if portal_mode in ["any", "super"] and username == SUPER_ADMIN_USER and password == SUPER_ADMIN_PASS:
        cart_backup = session.get('cart', {})
        session.clear()
        session['cart'] = cart_backup
        session.permanent = True
        session['role'] = 'super_admin'
        session['username'] = username
        session['login_timestamp'] = datetime.now().timestamp()
        log_activity("super_admin", username, "LOGIN", "Super Admin signed in")
        return "super_admin"

    # Check Vendor Accounts in vendors.xlsx
    vendors = load_vendors()
    vendor = next((v for v in vendors if v['username'].strip() == username and v['password'].strip() == password), None)

    if vendor:
        if not vendor['active']:
            return "disabled"

        cart_backup = session.get('cart', {})
        session.clear()
        session['cart'] = cart_backup
        session.permanent = True
        session['role'] = 'vendor'
        session['vendor_id'] = vendor['vendor_id']
        session['shop_name'] = vendor['shop_name']
        session['username'] = vendor['username']
        session['login_timestamp'] = datetime.now().timestamp()
        log_activity("vendor", vendor['vendor_id'], "LOGIN", f"Vendor '{vendor['shop_name']}' signed in")
        return "vendor"

    return None


@app.route('/admin/login', methods=['GET', 'POST'])
def admin_login():
    if request.method == 'POST':
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '').strip()

        auth_result = _authenticate_user(username, password, portal_mode="any")
        if auth_result == "super_admin":
            flash("Welcome Super Admin! Session valid for 24 hours.", "success")
            return redirect(url_for('super_admin_dashboard'))
        elif auth_result == "vendor":
            flash(f"Welcome {session.get('shop_name')}! Vendor session valid for 24 hours.", "success")
            return redirect(url_for('vendor_dashboard'))
        elif auth_result == "disabled":
            flash("Your vendor account is disabled. Contact Super Admin.", "danger")
            return redirect(url_for('admin_login'))
        else:
            flash("Invalid Username or Password.", "danger")
            return redirect(url_for('admin_login'))

    if session.get('role') == 'super_admin':
        return redirect(url_for('super_admin_dashboard'))
    if session.get('role') == 'vendor':
        return redirect(url_for('vendor_dashboard'))

    return render_template('login.html', login_title="Admin & Vendor Portal", post_url=url_for('admin_login'))


@app.route('/vendor/login', methods=['GET', 'POST'])
def vendor_login():
    """Dedicated shareable Vendor Login URL that never redirects to Super Admin."""
    if request.method == 'POST':
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '').strip()

        auth_result = _authenticate_user(username, password, portal_mode="vendor_only")
        if auth_result == "vendor":
            flash(f"Welcome {session.get('shop_name')}! Session valid for 24 hours.", "success")
            return redirect(url_for('vendor_dashboard'))
        elif auth_result == "disabled":
            flash("Your vendor account is disabled. Contact Super Admin.", "danger")
            return redirect(url_for('vendor_login'))
        else:
            flash("Invalid Vendor Username or Password.", "danger")
            return redirect(url_for('vendor_login'))

    if session.get('role') == 'vendor':
        return redirect(url_for('vendor_dashboard'))

    return render_template('login.html', login_title="Vendor Partner Login", post_url=url_for('vendor_login'))


@app.route('/admin/logout')
def admin_logout():
    role = session.get('role', 'user')
    actor = session.get('vendor_id') or session.get('username', 'unknown')
    if role in ['super_admin', 'vendor']:
        log_activity(role, actor, "LOGOUT", f"{actor} logged out")
    session.clear()
    flash("You have been logged out.", "info")
    return redirect(url_for('vendor_login' if role == 'vendor' else 'admin_login'))


# ==================== PAGE 1: SUPER ADMIN MASTER DASHBOARD + ANALYTICS + LOGS ====================

@app.route('/super-admin')
@super_admin_required
def super_admin_dashboard():
    products = load_products()
    vendors = load_vendors()
    orders = load_orders()
    logs = load_logs()

    # Global Financial & Order Calculations
    total_products = len(products)
    total_stock_units = sum(p['quantity'] for p in products)
    total_order_lines = len(orders)
    cancelled_orders = [o for o in orders if o.get('status') == 'Cancelled']
    active_orders = [o for o in orders if o.get('status') != 'Cancelled']

    gross_revenue = sum(o['subtotal'] for o in orders)
    cancelled_amount = sum(o['subtotal'] for o in cancelled_orders)
    net_revenue = sum(o['subtotal'] for o in active_orders)

    summary_stats = {
        'total_products': total_products,
        'total_stock_units': total_stock_units,
        'total_orders': total_order_lines,
        'active_orders_count': len(active_orders),
        'cancelled_orders_count': len(cancelled_orders),
        'gross_revenue': round(gross_revenue, 2),
        'cancelled_amount': round(cancelled_amount, 2),
        'net_revenue': round(net_revenue, 2)
    }

    # Vendor-Wise Performance Breakdown
    vendor_breakdown = []
    for v in vendors:
        vid = v['vendor_id']
        v_prods = [p for p in products if p.get('vendor_id') == vid]
        v_orders = [o for o in orders if o.get('vendor_id') == vid]
        v_active = [o for o in v_orders if o.get('status') != 'Cancelled']
        v_cancelled = [o for o in v_orders if o.get('status') == 'Cancelled']

        vendor_breakdown.append({
            'vendor_id': vid,
            'shop_name': v['shop_name'],
            'active': v['active'],
            'product_count': len(v_prods),
            'stock_units': sum(p['quantity'] for p in v_prods),
            'total_orders': len(v_orders),
            'active_orders': len(v_active),
            'cancelled_orders': len(v_cancelled),
            'cancelled_value': round(sum(o['subtotal'] for o in v_cancelled), 2),
            'net_revenue': round(sum(o['subtotal'] for o in v_active), 2)
        })

    return render_template(
        'super_admin.html',
        products=products,
        vendors=vendors,
        orders=orders,
        logs=logs,
        stats=summary_stats,
        vendor_breakdown=vendor_breakdown
    )


@app.route('/super-admin/create-vendor', methods=['POST'])
@super_admin_required
def create_vendor():
    shop_name = request.form.get('shop_name', '').strip()
    username = request.form.get('username', '').strip()
    password = request.form.get('password', '').strip()

    if not shop_name or not username or not password:
        flash("Shop Name, Username, and Password are required.", "danger")
        return redirect(url_for('super_admin_dashboard'))

    df_vendors = pd.read_excel(VENDORS_EXCEL) if os.path.exists(VENDORS_EXCEL) else pd.DataFrame(
        columns=['vendor_id', 'shop_name', 'username', 'password', 'active']
    )

    if username in df_vendors['username'].astype(str).values:
        flash("Username already exists! Choose another login ID.", "warning")
        return redirect(url_for('super_admin_dashboard'))

    new_vendor_id = f"VEND{len(df_vendors) + 1:03d}"
    new_vendor = {
        'vendor_id': new_vendor_id,
        'shop_name': shop_name,
        'username': username,
        'password': password,
        'active': True
    }
    df_vendors = pd.concat([df_vendors, pd.DataFrame([new_vendor])], ignore_index=True)
    df_vendors.to_excel(VENDORS_EXCEL, index=False)

    log_activity("super_admin", session.get('username'), "CREATE_VENDOR", f"Created {new_vendor_id} ({shop_name}) | User: {username}")
    flash(f"Vendor Created! ID: {new_vendor_id} | Username: {username} | Password: {password}", "success")
    return redirect(url_for('super_admin_dashboard'))


@app.route('/super-admin/toggle-vendor/<vendor_id>', methods=['POST'])
@super_admin_required
def toggle_vendor(vendor_id):
    df_vendors = pd.read_excel(VENDORS_EXCEL)
    idx = df_vendors.index[df_vendors['vendor_id'] == vendor_id]
    if not idx.empty:
        new_state = not bool(df_vendors.at[idx[0], 'active'])
        df_vendors.at[idx[0], 'active'] = new_state
        df_vendors.to_excel(VENDORS_EXCEL, index=False)
        log_activity("super_admin", session.get('username'), "TOGGLE_VENDOR", f"Set {vendor_id} active={new_state}")
        flash(f"Updated active status for Vendor {vendor_id}.", "success")
    return redirect(url_for('super_admin_dashboard'))


@app.route('/super-admin/download/<file_type>')
@super_admin_required
def download_excel_file(file_type):
    paths = {'products': PRODUCTS_EXCEL, 'orders': ORDERS_EXCEL, 'vendors': VENDORS_EXCEL, 'logs': LOGS_EXCEL}
    target = paths.get(file_type)
    if target and os.path.exists(target):
        return send_file(target, as_attachment=True)
    flash("Requested Excel file not found.", "warning")
    return redirect(url_for('super_admin_dashboard'))


# ==================== PAGE 2: VENDOR ADMIN DASHBOARD (STRICTLY ISOLATED) ====================

@app.route('/vendor/dashboard')
@vendor_or_super_required
def vendor_dashboard():
    if session.get('role') == 'super_admin':
        return redirect(url_for('super_admin_dashboard'))

    my_vendor_id = session.get('vendor_id')
    my_products = [p for p in load_products() if p.get('vendor_id') == my_vendor_id]
    my_orders = [o for o in load_orders() if o.get('vendor_id') == my_vendor_id]

    active_orders = [o for o in my_orders if o.get('status') != 'Cancelled']
    cancelled_orders = [o for o in my_orders if o.get('status') == 'Cancelled']

    vendor_stats = {
        'total_products': len(my_products),
        'total_orders': len(my_orders),
        'cancelled_orders': len(cancelled_orders),
        'net_revenue': round(sum(o['subtotal'] for o in active_orders), 2)
    }

    return render_template(
        'vendor_admin.html',
        products=my_products,
        orders=my_orders,
        vendor_id=my_vendor_id,
        shop_name=session.get('shop_name'),
        stats=vendor_stats
    )


@app.route('/admin/product/add', methods=['POST'])
@vendor_or_super_required
def add_product():
    if session.get('role') == 'super_admin':
        vendor_id = request.form.get('vendor_id', 'VEND001').strip()
        actor_id = session.get('username')
    else:
        vendor_id = session.get('vendor_id')
        actor_id = vendor_id

    name = request.form.get('name', '').strip()
    category = request.form.get('category', '').strip()
    sub_category = request.form.get('sub_category', '').strip()
    sub_sub_category = request.form.get('sub_sub_category', '').strip()
    price = float(request.form.get('price', 0.0))
    quantity = int(request.form.get('quantity', 0))
    sizes = request.form.get('sizes', 'Standard').strip() or 'Standard'
    features = request.form.get('features', '').strip()
    description = request.form.get('description', '').strip()
    featured = (request.form.get('featured') == 'on') and (session.get('role') == 'super_admin')

    collected_images = []
    for file in request.files.getlist('image_files'):
        if file and file.filename and is_allowed_file(file.filename, ALLOWED_IMAGE_EXT):
            fname = f"img_{uuid.uuid4().hex[:8]}_{secure_filename(file.filename)}"
            file.save(os.path.join(MEDIA_UPLOAD_FOLDER, fname))
            collected_images.append(f"/static/uploads/{fname}")

    img_urls = request.form.get('image_url', '').strip()
    if img_urls:
        collected_images.extend([u.strip() for u in img_urls.replace('\n', ',').split(',') if u.strip()])

    video_url = request.form.get('video_url', '').strip()
    video_file = request.files.get('video_file')
    if video_file and video_file.filename and is_allowed_file(video_file.filename, ALLOWED_VIDEO_EXT):
        vname = f"vid_{uuid.uuid4().hex[:8]}_{secure_filename(video_file.filename)}"
        video_file.save(os.path.join(MEDIA_UPLOAD_FOLDER, vname))
        video_url = f"/static/uploads/{vname}"

    df = pd.read_excel(PRODUCTS_EXCEL) if os.path.exists(PRODUCTS_EXCEL) else pd.DataFrame()
    next_id = int(pd.to_numeric(df['id'], errors='coerce').max() + 1) if not df.empty else 1

    new_product = {
        'id': next_id,
        'vendor_id': vendor_id,
        'name': name,
        'category': category,
        'sub_category': sub_category,
        'sub_sub_category': sub_sub_category,
        'price': price,
        'description': description,
        'features': features,
        'image_url': ",".join(collected_images) or "https://images.unsplash.com/photo-1510591509098-f4fdc6d0ff04?w=600",
        'video_url': video_url,
        'sizes': sizes,
        'quantity': quantity,
        'featured': featured
    }

    df = pd.concat([df, pd.DataFrame([new_product])], ignore_index=True)
    save_products_df(df)
    log_activity(session.get('role'), actor_id, "ADD_PRODUCT", f"Added Product #{next_id} '{name}' for {vendor_id} (₹{price}, Qty: {quantity})")
    flash(f"Product '{name}' added successfully!", "success")
    return redirect(url_for('super_admin_dashboard' if session.get('role') == 'super_admin' else 'vendor_dashboard'))


@app.route('/admin/product/edit/<int:product_id>', methods=['GET', 'POST'])
@vendor_or_super_required
def edit_product(product_id):
    df = pd.read_excel(PRODUCTS_EXCEL)
    df['id'] = pd.to_numeric(df['id'], errors='coerce').fillna(0).astype(int)
    match = df[df['id'] == product_id]

    if match.empty:
        flash("Product not found.", "danger")
        return redirect(url_for('admin_login'))

    idx = match.index[0]
    if session.get('role') == 'vendor' and str(df.at[idx, 'vendor_id']) != session.get('vendor_id'):
        flash("Unauthorized: You can only modify your own shop's products.", "danger")
        return redirect(url_for('vendor_dashboard'))

    if request.method == 'POST':
        df.at[idx, 'name'] = request.form.get('name', '').strip()
        df.at[idx, 'category'] = request.form.get('category', '').strip()
        df.at[idx, 'sub_category'] = request.form.get('sub_category', '').strip()
        df.at[idx, 'sub_sub_category'] = request.form.get('sub_sub_category', '').strip()
        df.at[idx, 'price'] = float(request.form.get('price', 0.0))
        df.at[idx, 'quantity'] = int(request.form.get('quantity', 0))
        df.at[idx, 'sizes'] = request.form.get('sizes', '').strip()
        df.at[idx, 'features'] = request.form.get('features', '').strip()
        df.at[idx, 'description'] = request.form.get('description', '').strip()

        if session.get('role') == 'super_admin':
            df.at[idx, 'featured'] = request.form.get('featured') == 'on'

        existing_urls = [u.strip() for u in request.form.get('image_url', '').replace('\n', ',').split(',') if u.strip()]
        for file in request.files.getlist('image_files'):
            if file and file.filename and is_allowed_file(file.filename, ALLOWED_IMAGE_EXT):
                fname = f"img_{uuid.uuid4().hex[:8]}_{secure_filename(file.filename)}"
                file.save(os.path.join(MEDIA_UPLOAD_FOLDER, fname))
                existing_urls.append(f"/static/uploads/{fname}")
        df.at[idx, 'image_url'] = ",".join(existing_urls)

        video_url = request.form.get('video_url', '').strip()
        video_file = request.files.get('video_file')
        if video_file and video_file.filename and is_allowed_file(video_file.filename, ALLOWED_VIDEO_EXT):
            vname = f"vid_{uuid.uuid4().hex[:8]}_{secure_filename(video_file.filename)}"
            video_file.save(os.path.join(MEDIA_UPLOAD_FOLDER, vname))
            video_url = f"/static/uploads/{vname}"
        df.at[idx, 'video_url'] = video_url

        save_products_df(df)
        actor_id = session.get('username') if session.get('role') == 'super_admin' else session.get('vendor_id')
        log_activity(session.get('role'), actor_id, "EDIT_PRODUCT", f"Edited Product #{product_id} ('{df.at[idx, 'name']}')")
        flash("Product updated successfully!", "success")
        return redirect(url_for('super_admin_dashboard' if session.get('role') == 'super_admin' else 'vendor_dashboard'))

    product = match.iloc[0].fillna('').to_dict()
    return render_template('edit_product.html', product=product)


@app.route('/admin/product/delete/<int:product_id>', methods=['POST'])
@vendor_or_super_required
def delete_product(product_id):
    df = pd.read_excel(PRODUCTS_EXCEL)
    df['id'] = pd.to_numeric(df['id'], errors='coerce').fillna(0).astype(int)
    match = df[df['id'] == product_id]

    if not match.empty:
        if session.get('role') == 'vendor' and str(match.iloc[0]['vendor_id']) != session.get('vendor_id'):
            flash("Unauthorized: You cannot delete another vendor's product.", "danger")
            return redirect(url_for('vendor_dashboard'))

        prod_name = match.iloc[0]['name']
        df = df[df['id'] != product_id]
        save_products_df(df)
        actor_id = session.get('username') if session.get('role') == 'super_admin' else session.get('vendor_id')
        log_activity(session.get('role'), actor_id, "DELETE_PRODUCT", f"Deleted Product #{product_id} ('{prod_name}')")
        flash(f"Product #{product_id} deleted.", "success")

    return redirect(url_for('super_admin_dashboard' if session.get('role') == 'super_admin' else 'vendor_dashboard'))


@app.route('/admin/order/status/<int:order_id>/<int:product_id>', methods=['POST'])
@vendor_or_super_required
def update_order_status(order_id, product_id):
    new_status = request.form.get('status', 'Confirmed')
    df_orders = pd.read_excel(ORDERS_EXCEL)
    mask = (df_orders['order_id'] == order_id) & (df_orders['product_id'] == product_id)

    if session.get('role') == 'vendor':
        mask = mask & (df_orders['vendor_id'] == session.get('vendor_id'))

    if not df_orders[mask].empty:
        df_orders.loc[mask, 'status'] = new_status
        df_orders.to_excel(ORDERS_EXCEL, index=False)
        actor_id = session.get('username') if session.get('role') == 'super_admin' else session.get('vendor_id')
        log_activity(session.get('role'), actor_id, "ORDER_STATUS", f"Order #{order_id} (Product #{product_id}) -> {new_status}")
        flash(f"Order #{order_id} status updated to {new_status}.", "success")

    return redirect(url_for('super_admin_dashboard' if session.get('role') == 'super_admin' else 'vendor_dashboard'))


if __name__ == '__main__':
    if not os.path.exists(PRODUCTS_EXCEL) or not os.path.exists(LOGS_EXCEL):
        import subprocess
        subprocess.run(["python", "setup_excel.py"])
    app.run(debug=True, port=5000)
"""Gj02Mart.in - multi-vendor marketplace (Excel-backed) + 3D Virtual Try-On.

Security & reliability notes
----------------------------
- CSRF token required on every POST.
- Passwords hashed (werkzeug); legacy plaintext vendor passwords are migrated at startup.
- SECRET_KEY / admin credentials load from .env or environment variables.
- Login + checkout + order-lookup + review + virtual try-on rate limiting.
- Excel read-modify-write is serialised with a cross-process file lock.
- Uploads are verified by file signature, renamed, and size-limited.
- Customer order lookup needs mobile number (filtered & grouped by order_id).
- Excel formula injection is neutralised on every write.
- Daily automatic backups of all Excel databases.
- 3D Virtual Try-On Blueprint integrated with Pillow image sanitization.
"""
import contextlib
import hmac
import io
import math
import os
import re
import secrets
import shutil
import threading
import time
import uuid
from collections import Counter
from datetime import datetime, timedelta
from functools import wraps
from urllib.parse import urljoin, urlparse

import pandas as pd
from flask import (
    Flask,
    abort,
    flash,
    redirect,
    render_template,
    request,
    send_file,
    session,
    url_for,
)
from werkzeug.middleware.proxy_fix import ProxyFix
from werkzeug.security import check_password_hash, generate_password_hash

app = Flask(__name__)
BASE_DIR = app.root_path


# ==================== .ENV LOADER ====================

def _load_dotenv_file(dotenv_path: str):
    """Loads KEY=VALUE pairs from a local .env file without overriding existing OS env vars."""
    if not os.path.isfile(dotenv_path):
        return
    try:
        with open(dotenv_path, "r", encoding="utf-8") as fh:
            for raw_line in fh:
                line = raw_line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                key, _, val = line.partition("=")
                key = key.strip()
                val = val.strip()
                if len(val) >= 2 and val[0] == val[-1] and val[0] in {'"', "'"}:
                    val = val[1:-1]
                if key and key not in os.environ:
                    os.environ[key] = val
    except OSError:
        pass


_load_dotenv_file(os.path.join(BASE_DIR, ".env"))


# ==================== PATHS & CONSTANTS ====================

EXCEL_FOLDER = os.path.join(BASE_DIR, "uploads")
PRODUCTS_EXCEL = os.path.join(EXCEL_FOLDER, "products.xlsx")
ORDERS_EXCEL = os.path.join(EXCEL_FOLDER, "orders.xlsx")
VENDORS_EXCEL = os.path.join(EXCEL_FOLDER, "vendors.xlsx")
LOGS_EXCEL = os.path.join(EXCEL_FOLDER, "logs.xlsx")
REVIEWS_EXCEL = os.path.join(EXCEL_FOLDER, "reviews.xlsx")
BACKUP_FOLDER = os.path.join(EXCEL_FOLDER, "backups")
LOCK_PATH = os.path.join(EXCEL_FOLDER, ".db.lock")
os.makedirs(EXCEL_FOLDER, exist_ok=True)

MEDIA_UPLOAD_FOLDER = os.path.join(BASE_DIR, "static", "uploads")
os.makedirs(MEDIA_UPLOAD_FOLDER, exist_ok=True)

ENV = (os.environ.get("GJ02MART_ENV") or os.environ.get("GJMART_ENV") or "development").strip().lower()
IS_PRODUCTION = ENV == "production"

ALLOWED_IMAGE_EXT = {"png", "jpg", "jpeg", "gif", "webp"}
ALLOWED_VIDEO_EXT = {"mp4", "webm", "mov", "ogg"}
MAX_IMAGE_BYTES = 5 * 1024 * 1024
MAX_VIDEO_BYTES = 40 * 1024 * 1024
MAX_IMAGES_PER_PRODUCT = 8

DEFAULT_PRODUCT_IMAGE = "https://images.unsplash.com/photo-1523275335684-37898b6baf30?w=600"
DEFAULT_CATEGORY_IMAGE = "https://images.unsplash.com/photo-1607082348824-0a96f2a4b9da?w=600"

PRODUCT_COLUMNS = [
    "id", "vendor_id", "name", "brand", "category", "sub_category",
    "sub_sub_category", "mrp", "price", "description", "features",
    "image_url", "video_url", "sizes", "quantity", "featured",
]
ORDER_COLUMNS = [
    "order_id", "order_date", "customer_name", "customer_phone",
    "customer_address", "vendor_id", "product_id", "product_name",
    "size", "quantity", "unit_price", "subtotal", "status",
]
VENDOR_COLUMNS = ["vendor_id", "shop_name", "username", "password", "active"]
LOG_COLUMNS = ["timestamp", "actor_role", "actor_id", "action", "details"]
REVIEW_COLUMNS = [
    "review_id", "product_id", "reviewer_name", "rating",
    "title", "comment", "created_at", "verified_purchase",
]

STATUS_FLOW = ["Placed", "Confirmed", "Shipped", "Delivered"]
ALL_STATUSES = STATUS_FLOW + ["Cancelled"]
TERMINAL_STATUSES = {"Delivered", "Cancelled"}
CUSTOMER_CANCELLABLE = {"Placed", "Confirmed"}

PER_PAGE = 12
MAX_QTY_PER_ITEM = 10
MAX_CART_LINES = 30
MAX_LOG_ROWS = 5000
BACKUP_KEEP_DAYS = 14
FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r")
TRUE_SET = {"true", "1", "yes", "y"}


# ==================== SECRETS & SUPER ADMIN CREDENTIALS ====================

DEFAULT_SUPER_ADMIN_USER = "super_admin"
DEFAULT_SUPER_ADMIN_PASS = "Admin@12345"


def _write_private_file(path: str, text: str):
    fd = os.open(path, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    with os.fdopen(fd, "w") as fh:
        fh.write(text)


def _load_secret_key() -> str:
    env_key = os.environ.get("SECRET_KEY", "").strip()
    if env_key:
        return env_key
    path = os.path.join(EXCEL_FOLDER, ".secret_key")
    if os.path.exists(path):
        with open(path) as fh:
            stored = fh.read().strip()
        if stored:
            return stored
    key = secrets.token_hex(32)
    _write_private_file(path, key)
    return key


def _load_super_admin_credentials() -> tuple[str, str]:
    """Resolves Super Admin username and password hash from env/.env or defaults."""
    admin_user = os.environ.get("SUPER_ADMIN_USER", "").strip() or DEFAULT_SUPER_ADMIN_USER

    env_hash = os.environ.get("SUPER_ADMIN_PASS_HASH", "").strip()
    if env_hash and env_hash.startswith(("pbkdf2:", "scrypt:")):
        return admin_user, env_hash

    env_plain = os.environ.get("SUPER_ADMIN_PASS", "").strip()
    if env_plain:
        return admin_user, generate_password_hash(env_plain)

    return admin_user, generate_password_hash(DEFAULT_SUPER_ADMIN_PASS)


app.secret_key = _load_secret_key()
SUPER_ADMIN_USER, SUPER_ADMIN_HASH = _load_super_admin_credentials()
DUMMY_HASH = generate_password_hash(secrets.token_hex(8))

if os.environ.get("TRUST_PROXY", "1").strip() == "1":
    app.wsgi_app = ProxyFix(app.wsgi_app, x_for=1, x_proto=1, x_host=1)

USE_SECURE_COOKIES = os.environ.get("SESSION_COOKIE_SECURE", "0").strip() == "1"

app.config.update(
    MAX_CONTENT_LENGTH=60 * 1024 * 1024,
    SESSION_COOKIE_NAME="gj02mart_session",
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=USE_SECURE_COOKIES,
    PERMANENT_SESSION_LIFETIME=timedelta(days=1),
    TEMPLATES_AUTO_RELOAD=not IS_PRODUCTION,
)


# ==================== CROSS-PROCESS DATABASE LOCK ====================

try:
    import fcntl

    def _os_lock(fh, timeout):
        fcntl.flock(fh, fcntl.LOCK_EX)

    def _os_unlock(fh):
        fcntl.flock(fh, fcntl.LOCK_UN)
except ImportError:  # Windows
    import msvcrt

    def _os_lock(fh, timeout):
        deadline = time.time() + timeout
        while True:
            try:
                fh.seek(0)
                msvcrt.locking(fh.fileno(), msvcrt.LK_NBLCK, 1)
                return
            except OSError:
                if time.time() > deadline:
                    raise TimeoutError("Database is busy, please retry.")
                time.sleep(0.05)

    def _os_unlock(fh):
        fh.seek(0)
        msvcrt.locking(fh.fileno(), msvcrt.LK_UNLCK, 1)

_thread_lock = threading.RLock()
_lock_state = threading.local()


@contextlib.contextmanager
def db_lock(timeout: float = 15.0):
    """Serialises read-modify-write cycles across threads AND gunicorn workers. Re-entrant."""
    depth = getattr(_lock_state, "depth", 0)
    if depth > 0:
        _lock_state.depth = depth + 1
        try:
            yield
        finally:
            _lock_state.depth -= 1
        return

    if not _thread_lock.acquire(timeout=timeout):
        raise TimeoutError("Database is busy, please retry.")
    fh = open(LOCK_PATH, "a+")
    try:
        if os.path.getsize(LOCK_PATH) == 0:
            fh.write("0")
            fh.flush()
        _os_lock(fh, timeout)
        _lock_state.depth = 1
        yield
    finally:
        _lock_state.depth = 0
        try:
            _os_unlock(fh)
        except OSError:
            pass
        fh.close()
        _thread_lock.release()


# ==================== VALUE HELPERS ====================

def safe_int(value, default: int = 0) -> int:
    try:
        return int(float(value))
    except (ValueError, TypeError, OverflowError):
        return default


def safe_float(value, default=0.0):
    try:
        number = float(value)
    except (ValueError, TypeError):
        return default
    return round(number, 2) if math.isfinite(number) else default


def clean_text(value, max_len: int = 500) -> str:
    """Strips control characters and enforces a length cap."""
    text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(value or "")).strip()
    return text[:max_len]


def normalize_phone(raw):
    """Returns a valid 10-digit Indian mobile number, or None."""
    digits = re.sub(r"\D", "", raw or "")
    if len(digits) == 12 and digits.startswith("91"):
        digits = digits[2:]
    elif len(digits) == 11 and digits.startswith("0"):
        digits = digits[1:]
    return digits if re.fullmatch(r"[6-9]\d{9}", digits) else None


def phone_key(raw) -> str:
    return re.sub(r"\D", "", str(raw or ""))[-10:]


def split_csv(raw: str) -> list:
    return [s.strip() for s in str(raw or "").replace("\n", ",").split(",") if s.strip()]


def first_image(product: dict, fallback: str = DEFAULT_PRODUCT_IMAGE) -> str:
    imgs = split_csv(product.get("image_url", ""))
    return imgs[0] if imgs else fallback


def parse_media_urls(raw: str, limit: int = MAX_IMAGES_PER_PRODUCT) -> list:
    """Only local uploads or http(s) URLs are accepted (blocks javascript:, data:, etc.)."""
    urls = []
    for part in re.split(r"[,\n]", raw or ""):
        url = part.strip()
        if not url:
            continue
        local_ok = url.startswith("/static/uploads/") and ".." not in url
        remote_ok = re.fullmatch(r"https?://[^\s<>\"']+", url, re.IGNORECASE) is not None
        if local_ok or remote_ok:
            urls.append(url[:500])
    return urls[:limit]


def normalize_sizes(raw: str) -> str:
    seen, result = set(), []
    for item in split_csv(raw):
        item = clean_text(item.replace("::", " ").replace("|", " "), 40)
        if item and item.lower() not in seen:
            seen.add(item.lower())
            result.append(item)
    return ", ".join(result[:15]) or "Standard"


def validate_new_password(pw: str):
    if len(pw) < 8:
        return "Password must be at least 8 characters."
    if len(pw) > 128:
        return "Password is too long."
    if not re.search(r"[A-Za-z]", pw) or not re.search(r"\d", pw):
        return "Password must contain at least one letter and one number."
    return None


def is_hashed(value: str) -> bool:
    return str(value).startswith(("pbkdf2:", "scrypt:"))


def is_safe_url(target: str) -> bool:
    if not target:
        return False
    host = urlparse(request.host_url)
    test = urlparse(urljoin(request.host_url, target))
    return test.scheme in {"http", "https"} and host.netloc == test.netloc


def redirect_back(default_endpoint: str, **values):
    ref = request.referrer
    if ref and is_safe_url(ref):
        return redirect(ref)
    return redirect(url_for(default_endpoint, **values))


def client_ip() -> str:
    return request.remote_addr or "unknown"


# ==================== RATE LIMITING (in-memory, per process) ====================

_rate_hits: dict = {}
_rate_lock = threading.Lock()


def rate_count(bucket: str, key: str, window: int) -> int:
    now = time.time()
    with _rate_lock:
        hits = [t for t in _rate_hits.get((bucket, key), []) if now - t < window]
        _rate_hits[(bucket, key)] = hits
        return len(hits)


def rate_add(bucket: str, key: str):
    with _rate_lock:
        _rate_hits.setdefault((bucket, key), []).append(time.time())
        if len(_rate_hits) > 5000:
            cutoff = time.time() - 3600
            for k in [k for k, v in _rate_hits.items() if not v or v[-1] < cutoff]:
                _rate_hits.pop(k, None)


def rate_reset(bucket: str, key: str):
    with _rate_lock:
        _rate_hits.pop((bucket, key), None)


# ==================== EXCEL STORAGE ====================

def _neutralize(value):
    """Prevents Excel formula injection (=, +, -, @) in exported/stored cells."""
    if isinstance(value, str) and value.startswith(FORMULA_PREFIXES):
        return "'" + value
    return value


def write_excel_atomic(df: pd.DataFrame, target_path: str):
    """Writes to a temp file then atomically replaces the target."""
    df = df.copy()
    for col in df.columns:
        if not (pd.api.types.is_numeric_dtype(df[col]) or pd.api.types.is_bool_dtype(df[col])):
            df[col] = df[col].map(_neutralize)
    temp_path = f"{target_path}.{uuid.uuid4().hex[:6]}.tmp.xlsx"
    try:
        df.to_excel(temp_path, index=False)
        os.replace(temp_path, target_path)
    finally:
        if os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except OSError:
                pass


def _read_df(path: str, columns: list) -> pd.DataFrame:
    if os.path.exists(path):
        df = pd.read_excel(path, dtype=str)
        df.columns = [str(c).strip().lower() for c in df.columns]
    else:
        df = pd.DataFrame(columns=columns)
    for col in columns:
        if col not in df.columns:
            df[col] = ""
    df = df[columns].fillna("")
    for col in df.columns:
        df[col] = df[col].astype(str).replace("nan", "")
    return df


def _to_bool(value) -> bool:
    return str(value).strip().lower() in TRUE_SET


def read_products_df() -> pd.DataFrame:
    df = _read_df(PRODUCTS_EXCEL, PRODUCT_COLUMNS)
    df["id"] = pd.to_numeric(df["id"], errors="coerce").fillna(0).astype(int)
    df["price"] = pd.to_numeric(df["price"], errors="coerce").fillna(0.0).astype(float)
    df["mrp"] = pd.to_numeric(df["mrp"], errors="coerce").fillna(0.0).astype(float)
    df.loc[df["mrp"] <= 0, "mrp"] = df["price"]
    df["quantity"] = pd.to_numeric(df["quantity"], errors="coerce").fillna(0).astype(int)
    df["featured"] = df["featured"].map(_to_bool).astype(bool)
    return df


def read_orders_df() -> pd.DataFrame:
    df = _read_df(ORDERS_EXCEL, ORDER_COLUMNS)
    for col in ("order_id", "product_id"):
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(int)
    df["quantity"] = pd.to_numeric(df["quantity"], errors="coerce").fillna(1).astype(int)
    for col in ("unit_price", "subtotal"):
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0).astype(float)
    df["customer_phone"] = df["customer_phone"].map(lambda v: re.sub(r"\.0$", "", str(v)))
    return df


def read_vendors_df() -> pd.DataFrame:
    df = _read_df(VENDORS_EXCEL, VENDOR_COLUMNS)
    df["active"] = df["active"].map(_to_bool).astype(bool)
    for col in ("vendor_id", "shop_name", "username", "password"):
        df[col] = df[col].str.strip()
    return df


def read_reviews_df() -> pd.DataFrame:
    df = _read_df(REVIEWS_EXCEL, REVIEW_COLUMNS)
    df["review_id"] = pd.to_numeric(df["review_id"], errors="coerce").fillna(0).astype(int)
    df["product_id"] = pd.to_numeric(df["product_id"], errors="coerce").fillna(0).astype(int)
    df["rating"] = pd.to_numeric(df["rating"], errors="coerce").fillna(5).astype(int).clip(1, 5)
    df["verified_purchase"] = df["verified_purchase"].map(_to_bool).astype(bool)
    return df


def ensure_excel_databases():
    seed_flag = os.environ.get("GJ02MART_SEED_DEMO") or os.environ.get("GJMART_SEED_DEMO") or "1"
    with db_lock():
        if (
            not os.path.exists(PRODUCTS_EXCEL)
            and not os.path.exists(VENDORS_EXCEL)
            and seed_flag == "1"
        ):
            try:
                import setup_excel
                setup_excel.initialize(BASE_DIR)
            except Exception as exc:
                app.logger.error(f"Demo data seeding failed: {exc}")

        for path, cols in (
            (PRODUCTS_EXCEL, PRODUCT_COLUMNS),
            (ORDERS_EXCEL, ORDER_COLUMNS),
            (VENDORS_EXCEL, VENDOR_COLUMNS),
            (LOGS_EXCEL, LOG_COLUMNS),
            (REVIEWS_EXCEL, REVIEW_COLUMNS),
        ):
            if not os.path.exists(path):
                write_excel_atomic(pd.DataFrame(columns=cols), path)


def migrate_vendor_passwords():
    """One-time upgrade: hashes any plaintext seller password found in vendors.xlsx."""
    with db_lock():
        df = read_vendors_df()
        upgraded = 0
        for idx, pw in df["password"].items():
            if pw and not is_hashed(pw):
                df.at[idx, "password"] = generate_password_hash(pw)
                upgraded += 1
        if upgraded:
            write_excel_atomic(df, VENDORS_EXCEL)
            log_activity("system", "startup", "PASSWORD_MIGRATION", f"Hashed {upgraded} plaintext seller password(s)")


_last_backup_day = None


def maybe_backup():
    """Copies all Excel databases once per day into uploads/backups/YYYY-MM-DD."""
    global _last_backup_day
    today = datetime.now().strftime("%Y-%m-%d")
    if _last_backup_day == today:
        return
    _last_backup_day = today
    try:
        dest = os.path.join(BACKUP_FOLDER, today)
        if not os.path.exists(dest):
            os.makedirs(dest, exist_ok=True)
            for path in (PRODUCTS_EXCEL, ORDERS_EXCEL, VENDORS_EXCEL, LOGS_EXCEL, REVIEWS_EXCEL):
                if os.path.exists(path):
                    shutil.copy2(path, dest)
        cutoff = (datetime.now() - timedelta(days=BACKUP_KEEP_DAYS)).strftime("%Y-%m-%d")
        for folder in os.listdir(BACKUP_FOLDER):
            if re.fullmatch(r"\d{4}-\d{2}-\d{2}", folder) and folder < cutoff:
                shutil.rmtree(os.path.join(BACKUP_FOLDER, folder), ignore_errors=True)
    except Exception as exc:
        app.logger.error(f"Backup failed: {exc}")


def log_activity(actor_role: str, actor_id: str, action: str, details: str):
    """Appends an audit event to logs.xlsx (capped at MAX_LOG_ROWS)."""
    try:
        with db_lock():
            df_logs = _read_df(LOGS_EXCEL, LOG_COLUMNS)[LOG_COLUMNS]
            entry = pd.DataFrame([{
                "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "actor_role": clean_text(actor_role, 30),
                "actor_id": clean_text(actor_id, 60),
                "action": clean_text(action, 40),
                "details": clean_text(details, 400),
            }])
            df_logs = pd.concat([df_logs, entry], ignore_index=True).tail(MAX_LOG_ROWS)
            write_excel_atomic(df_logs, LOGS_EXCEL)
    except Exception as exc:
        app.logger.error(f"Activity log write failed: {exc}")


# ==================== CACHED LOADERS ====================

_cache: dict = {}
_cache_lock = threading.Lock()


def _sig(path: str):
    try:
        st = os.stat(path)
        return (st.st_mtime_ns, st.st_size)
    except OSError:
        return None


def _cached(path: str, builder):
    """Re-reads an Excel file only when it changed on disk."""
    sig = _sig(path)
    if sig is None:
        return []
    with _cache_lock:
        entry = _cache.get(path)
        rows = entry[1] if entry and entry[0] == sig else None
    if rows is None:
        try:
            rows = builder()
        except Exception as exc:
            app.logger.error(f"Error reading {os.path.basename(path)}: {exc}")
            return []
        with _cache_lock:
            _cache[path] = (sig, rows)
    return [dict(r) for r in rows]


def load_products() -> list:
    return _cached(PRODUCTS_EXCEL, lambda: read_products_df().to_dict(orient="records"))


def load_vendors() -> list:
    return _cached(VENDORS_EXCEL, lambda: read_vendors_df().to_dict(orient="records"))


def load_orders() -> list:
    return _cached(ORDERS_EXCEL, lambda: read_orders_df().to_dict(orient="records"))


def load_reviews() -> list:
    return _cached(REVIEWS_EXCEL, lambda: read_reviews_df().to_dict(orient="records"))


def load_logs(limit: int = 500) -> list:
    rows = _cached(LOGS_EXCEL, lambda: _read_df(LOGS_EXCEL, LOG_COLUMNS).to_dict(orient="records"))
    return rows[::-1][:limit]


def get_rating_summary(product_id: int | None = None) -> dict:
    """Returns {product_id: {'avg': float, 'count': int}} across stored reviews."""
    grouped: dict[int, list[int]] = {}
    for r in load_reviews():
        pid = int(r["product_id"])
        if product_id is not None and pid != product_id:
            continue
        grouped.setdefault(pid, []).append(int(r["rating"]))

    summary = {}
    for pid, scores in grouped.items():
        summary[pid] = {
            "avg": round(sum(scores) / len(scores), 1),
            "count": len(scores),
        }
    return summary


def load_storefront_products() -> list:
    """Products customers may see/buy: named, and not from a disabled seller."""
    disabled = {v["vendor_id"] for v in load_vendors() if not v["active"]}
    return [p for p in load_products() if p.get("name") and p.get("vendor_id") not in disabled]


def public_vendors() -> list:
    return [{k: v for k, v in vendor.items() if k != "password"} for vendor in load_vendors()]


# ==================== MEDIA UPLOADS ====================

def _stream_size(stream) -> int:
    stream.seek(0, os.SEEK_END)
    size = stream.tell()
    stream.seek(0)
    return size


def _looks_like_image(stream) -> bool:
    head = stream.read(16)
    stream.seek(0)
    return (
        head.startswith(b"\x89PNG\r\n\x1a\n")
        or head[:3] == b"\xff\xd8\xff"
        or head[:6] in (b"GIF87a", b"GIF89a")
        or (head[:4] == b"RIFF" and head[8:12] == b"WEBP")
    )


def _looks_like_video(stream) -> bool:
    head = stream.read(16)
    stream.seek(0)
    return (
        head[4:8] in (b"ftyp", b"moov", b"mdat", b"wide", b"free")
        or head[:4] == b"\x1a\x45\xdf\xa3"
        or head[:4] == b"OggS"
    )


def _ext(filename: str) -> str:
    return filename.rsplit(".", 1)[1].lower() if "." in filename else ""


def save_uploaded_media(files, video_file=None):
    """Validates by file signature + size, stores under random names. Returns (images, video, skipped)."""
    saved_images, skipped = [], 0
    for file in files:
        if not file or not file.filename:
            continue
        ext = _ext(file.filename)
        if (
            ext in ALLOWED_IMAGE_EXT
            and len(saved_images) < MAX_IMAGES_PER_PRODUCT
            and _stream_size(file.stream) <= MAX_IMAGE_BYTES
            and _looks_like_image(file.stream)
        ):
            fname = f"img_{uuid.uuid4().hex}.{ext}"
            file.save(os.path.join(MEDIA_UPLOAD_FOLDER, fname))
            saved_images.append(f"/static/uploads/{fname}")
        else:
            skipped += 1

    saved_video = ""
    if video_file and video_file.filename:
        ext = _ext(video_file.filename)
        if (
            ext in ALLOWED_VIDEO_EXT
            and _stream_size(video_file.stream) <= MAX_VIDEO_BYTES
            and _looks_like_video(video_file.stream)
        ):
            vname = f"vid_{uuid.uuid4().hex}.{ext}"
            video_file.save(os.path.join(MEDIA_UPLOAD_FOLDER, vname))
            saved_video = f"/static/uploads/{vname}"
        else:
            skipped += 1
    return saved_images, saved_video, skipped


def cleanup_orphan_media(candidate_urls, remaining_df: pd.DataFrame):
    """Deletes uploaded files no longer referenced by any product."""
    in_use = set()
    for col in ("image_url", "video_url"):
        for cell in remaining_df[col]:
            in_use.update(split_csv(cell))
    for url in set(candidate_urls) - in_use:
        if not url.startswith("/static/uploads/"):
            continue
        path = os.path.join(MEDIA_UPLOAD_FOLDER, os.path.basename(url))
        if os.path.isfile(path):
            try:
                os.remove(path)
            except OSError:
                pass


# ==================== STARTUP ====================

ensure_excel_databases()
migrate_vendor_passwords()
maybe_backup()


# ==================== TEMPLATE CONTEXT ====================

def csrf_token() -> str:
    token = session.get("_csrf")
    if not token:
        token = secrets.token_urlsafe(32)
        session["_csrf"] = token
    return token


app.jinja_env.globals["csrf_token"] = csrf_token

_nav_cache = {"sig": None, "tree": {}}


def _build_nav_tree() -> dict:
    sig = (_sig(PRODUCTS_EXCEL), _sig(VENDORS_EXCEL))
    if _nav_cache["sig"] == sig:
        return _nav_cache["tree"]
    tree = {}
    for p in load_storefront_products():
        cat, sub, sub_sub = (p.get(k, "").strip() for k in ("category", "sub_category", "sub_sub_category"))
        if not cat:
            continue
        tree.setdefault(cat, {})
        if sub:
            tree[cat].setdefault(sub, set())
            if sub_sub:
                tree[cat][sub].add(sub_sub)
    formatted = {c: {s: sorted(tree[c][s]) for s in sorted(tree[c])} for c in sorted(tree)}
    _nav_cache.update(sig=sig, tree=formatted)
    return formatted


@app.context_processor
def inject_storefront_navigation():
    cart = session.get("cart", {})
    cart_count = sum(safe_int(q, 0) for q in cart.values()) if isinstance(cart, dict) else 0
    return {"nav_categories": _build_nav_tree(), "cart_count": cart_count, "site_name": "Gj02Mart"}


# ==================== REQUEST HOOKS ====================

@app.before_request
def csrf_protect():
    if request.method in {"POST", "PUT", "PATCH", "DELETE"}:
        sent = request.form.get("csrf_token") or request.headers.get("X-CSRF-Token", "")
        expected = session.get("_csrf", "")
        if not expected or not sent or not hmac.compare_digest(sent.encode(), expected.encode()):
            abort(400, description="csrf")


@app.before_request
def enforce_session_rules():
    if request.endpoint == "static":
        return None
    maybe_backup()

    role = session.get("role")
    if role not in {"super_admin", "vendor"}:
        return None

    login_ts = session.get("login_timestamp")
    expired = not login_ts or (datetime.now().timestamp() - float(login_ts)) > 86400
    revoked = False
    if role == "vendor":
        vendor = next((v for v in load_vendors() if v["vendor_id"] == session.get("vendor_id")), None)
        revoked = vendor is None or not vendor["active"]

    if expired or revoked:
        session.clear()
        flash(
            "Your seller account was disabled." if revoked else "Your 24-hour login session has expired. Please sign in again.",
            "warning",
        )
        return redirect(url_for("vendor_login" if role == "vendor" else "admin_login"))
    return None


_PRIVATE_PREFIXES = ("/admin", "/super-admin", "/vendor", "/track", "/order", "/checkout", "/cart", "/virtual-tryon", "/api/")


@app.after_request
def set_security_headers(resp):
    resp.headers.setdefault("X-Content-Type-Options", "nosniff")
    resp.headers.setdefault("X-Frame-Options", "SAMEORIGIN")
    resp.headers.setdefault("Referrer-Policy", "strict-origin-when-cross-origin")
    resp.headers.setdefault("Permissions-Policy", "geolocation=(), microphone=(), camera=(), payment=()")
    resp.headers.setdefault(
        "Content-Security-Policy",
        "default-src 'self'; "
        "img-src 'self' data: https:; media-src 'self' https:; "
        "style-src 'self' 'unsafe-inline' https://cdnjs.cloudflare.com https://fonts.googleapis.com; "
        "font-src 'self' https://cdnjs.cloudflare.com https://fonts.gstatic.com; "
        "script-src 'self' 'unsafe-inline' https://cdnjs.cloudflare.com https://unpkg.com https://cdn.jsdelivr.net; "
        "connect-src 'self'; frame-ancestors 'self'; base-uri 'self'; form-action 'self'; object-src 'none'",
    )
    if request.path.startswith(_PRIVATE_PREFIXES) or session.get("role"):
        resp.headers["Cache-Control"] = "no-store"
    if request.is_secure:
        resp.headers.setdefault("Strict-Transport-Security", "max-age=31536000; includeSubDomains")
    return resp


def super_admin_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if session.get("role") != "super_admin":
            flash("Super Admin access required.", "danger")
            return redirect(url_for("admin_login"))
        return fn(*args, **kwargs)
    return wrapper


def vendor_or_super_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if session.get("role") not in {"super_admin", "vendor"}:
            flash("Please sign in to access your dashboard.", "warning")
            return redirect(url_for("admin_login"))
        return fn(*args, **kwargs)
    return wrapper


def vendor_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if session.get("role") != "vendor":
            flash("Please sign in with your seller account.", "warning")
            return redirect(url_for("vendor_login"))
        return fn(*args, **kwargs)
    return wrapper


# ==================== ERROR PAGES ====================

def _error_page(code: int, title: str, message: str):
    try:
        return render_template("error.html", code=code, title=title, message=message), code
    except Exception:
        return f"<h1>{code} - {title}</h1><p>{message}</p>", code


@app.errorhandler(400)
def bad_request(err):
    if getattr(err, "description", "") == "csrf":
        return _error_page(400, "Security check failed",
                           "Your session expired or the form was invalid. Go back, refresh the page and try again.")
    return _error_page(400, "Bad request", "We couldn't understand that request.")


@app.errorhandler(403)
def forbidden(_err):
    return _error_page(403, "Access denied", "You don't have permission to view this page.")


@app.errorhandler(404)
def not_found(_err):
    return _error_page(404, "Page not found", "The page or product you're looking for doesn't exist or is no longer available.")


@app.errorhandler(405)
def method_not_allowed(_err):
    return _error_page(405, "Action not allowed", "That action isn't supported here.")


@app.errorhandler(413)
def too_large(_err):
    return _error_page(413, "Upload too large", "The files you uploaded are too large. Use images under 5 MB and video under 40 MB.")


@app.errorhandler(500)
def server_error(_err):
    return _error_page(500, "Something went wrong", "We hit an unexpected problem. Please try again in a moment.")


@app.route("/healthz")
def healthz():
    return "ok", 200, {"Content-Type": "text/plain"}


# ==================== PUBLIC STOREFRONT ====================

@app.route("/")
def home():
    products = load_storefront_products()
    ranked = sorted(products, key=lambda p: p["quantity"] <= 0)
    featured_products = [p for p in ranked if p.get("featured")][:8] or ranked[:8]

    counts, images = Counter(), {}
    for p in products:
        cat = p.get("category", "").strip()
        if not cat:
            continue
        counts[cat] += 1
        if not images.get(cat):
            images[cat] = first_image(p, "")
    category_cards = [
        {"name": c, "image": images.get(c) or DEFAULT_CATEGORY_IMAGE, "count": n} for c, n in counts.items()
    ]
    return render_template(
        "home.html",
        featured_products=featured_products,
        category_cards=category_cards,
        ratings=get_rating_summary(),
    )


@app.route("/categories")
@app.route("/categories/<category>")
@app.route("/categories/<category>/<sub_category>")
def categories_page(category=None, sub_category=None):
    products = load_storefront_products()
    items_map = {}

    def bump(label, link):
        return items_map.setdefault(label, {"name": label, "image": "", "count": 0, "link": link})

    if not category:
        level = "category"
        for p in products:
            val = p.get("category", "").strip()
            if val:
                entry = bump(val, url_for("categories_page", category=val))
                entry["count"] += 1
                entry["image"] = entry["image"] or first_image(p, "")
    elif not sub_category:
        level = "sub_category"
        for p in products:
            if p.get("category", "").lower() == category.lower():
                val = p.get("sub_category", "").strip() or "General"
                entry = bump(val, url_for("categories_page", category=category, sub_category=val))
                entry["count"] += 1
                entry["image"] = entry["image"] or first_image(p, "")
    else:
        level = "sub_sub_category"
        for p in products:
            if p.get("category", "").lower() == category.lower() and (
                p.get("sub_category", "").lower() == sub_category.lower() or sub_category == "General"
            ):
                val = p.get("sub_sub_category", "").strip() or "All Items"
                entry = bump(val, url_for("product_listing", category=category,
                                          sub_category=sub_category, sub_sub_category=val))
                entry["count"] += 1
                entry["image"] = entry["image"] or first_image(p, "")

    items = list(items_map.values())
    for item in items:
        item["image"] = item["image"] or DEFAULT_CATEGORY_IMAGE
    return render_template("categories.html", items=items, level=level,
                           current_category=category, current_sub_category=sub_category)


def _arg(name: str, limit: int = 100) -> str:
    return request.args.get(name, "").strip()[:limit]


@app.route("/products")
def product_listing():
    products = load_storefront_products()
    cat, sub_cat, sub_sub_cat = _arg("category"), _arg("sub_category"), _arg("sub_sub_category")
    q_raw = _arg("q")
    sort_by = _arg("sort")
    if sort_by not in {"price_asc", "price_desc", "newest"}:
        sort_by = ""
    min_price = safe_float(_arg("min_price", 12), None)
    max_price = safe_float(_arg("max_price", 12), None)

    in_cat = [p for p in products if not cat or p["category"].lower() == cat.lower()]
    sub_options = sorted({p["sub_category"] for p in in_cat if p["sub_category"]}) if cat else []
    in_sub = [p for p in in_cat if not sub_cat or sub_cat == "General" or p["sub_category"].lower() == sub_cat.lower()]
    sub_sub_options = sorted({p["sub_sub_category"] for p in in_sub if p["sub_sub_category"]}) if (cat and sub_cat) else []

    filtered = in_sub
    if sub_sub_cat and sub_sub_cat != "All Items":
        filtered = [p for p in filtered if p["sub_sub_category"].lower() == sub_sub_cat.lower()]
    if q_raw:
        tokens = q_raw.lower().split()
        def haystack(p):
            return " ".join(p.get(f, "") for f in
                            ("name", "brand", "description", "features", "category", "sub_category", "sub_sub_category")).lower()
        filtered = [p for p in filtered if all(t in haystack(p) for t in tokens)]
    if min_price is not None:
        filtered = [p for p in filtered if p["price"] >= min_price]
    if max_price is not None:
        filtered = [p for p in filtered if p["price"] <= max_price]

    if sort_by == "price_asc":
        filtered.sort(key=lambda x: x["price"])
    elif sort_by == "price_desc":
        filtered.sort(key=lambda x: x["price"], reverse=True)
    elif sort_by == "newest":
        filtered.sort(key=lambda x: x["id"], reverse=True)
    else:
        filtered.sort(key=lambda x: (not x.get("featured"), x["quantity"] <= 0))

    total = len(filtered)
    total_pages = max(1, math.ceil(total / PER_PAGE))
    page = min(max(1, safe_int(_arg("page", 6), 1)), total_pages)
    page_items = filtered[(page - 1) * PER_PAGE: page * PER_PAGE]

    page_args = {k: v for k, v in {
        "category": cat, "sub_category": sub_cat, "sub_sub_category": sub_sub_cat, "q": q_raw,
        "sort": sort_by, "min_price": _arg("min_price", 12), "max_price": _arg("max_price", 12),
    }.items() if v}

    return render_template(
        "products.html",
        products=page_items,
        total_results=total,
        page=page,
        total_pages=total_pages,
        page_args=page_args,
        categories=sorted({p["category"] for p in products if p.get("category")}),
        sub_options=sub_options,
        sub_sub_options=sub_sub_options,
        selected_category=cat,
        selected_sub_category=sub_cat,
        selected_sub_sub_category=sub_sub_cat,
        search_query=q_raw,
        sort_by=sort_by,
        min_price=_arg("min_price", 12),
        max_price=_arg("max_price", 12),
        ratings=get_rating_summary(),
    )


@app.route("/product/<int:product_id>")
def product_detail(product_id):
    products = load_storefront_products()
    product = next((p for p in products if p["id"] == product_id), None)
    if not product:
        abort(404)

    vendors = {v["vendor_id"]: v["shop_name"] for v in load_vendors()}
    product["gallery_images"] = split_csv(product.get("image_url", "")) or [DEFAULT_PRODUCT_IMAGE]
    product["features_list"] = [f.strip() for f in product.get("features", "").replace("|", ",").split(",") if f.strip()]
    product["sizes_list"] = split_csv(product.get("sizes", "")) or ["Standard"]
    product["shop_name"] = vendors.get(product.get("vendor_id"), "Gj02Mart Verified Seller")

    mrp = safe_float(product.get("mrp"), product["price"])
    price = safe_float(product.get("price"), 0.0)
    product["mrp"] = max(mrp, price)
    product["discount_pct"] = int(round(((product["mrp"] - price) / product["mrp"]) * 100)) if product["mrp"] > price > 0 else 0

    product_reviews = sorted(
        (r for r in load_reviews() if r["product_id"] == product_id),
        key=lambda r: r["review_id"],
        reverse=True,
    )
    rating_info = get_rating_summary(product_id).get(product_id, {"avg": 0.0, "count": 0})

    related = sorted(
        (p for p in products if p["category"] == product["category"] and p["id"] != product_id),
        key=lambda p: (p["quantity"] <= 0, p["sub_category"] != product["sub_category"]),
    )[:4]
    return render_template(
        "product_detail.html",
        product=product,
        related=related,
        reviews=product_reviews,
        rating_info=rating_info,
        ratings=get_rating_summary(),
    )


@app.route("/product/<int:product_id>/review", methods=["POST"])
def add_product_review(product_id):
    product = next((p for p in load_storefront_products() if p["id"] == product_id), None)
    if not product:
        abort(404)

    if rate_count("review", client_ip(), 3600) >= 10:
        flash("Too many reviews submitted from this device. Please try again later.", "danger")
        return redirect(url_for("product_detail", product_id=product_id))

    reviewer_name = clean_text(request.form.get("reviewer_name"), 60)
    phone = normalize_phone(request.form.get("reviewer_phone"))
    rating = safe_int(request.form.get("rating"), 0)
    title = clean_text(request.form.get("title"), 100)
    comment = clean_text(request.form.get("comment"), 1000)

    if len(reviewer_name) < 2:
        flash("Please enter your name.", "warning")
        return redirect(url_for("product_detail", product_id=product_id))
    if rating not in {1, 2, 3, 4, 5}:
        flash("Please select a star rating between 1 and 5.", "warning")
        return redirect(url_for("product_detail", product_id=product_id))
    if len(comment) < 5:
        flash("Please write at least a short review comment.", "warning")
        return redirect(url_for("product_detail", product_id=product_id))

    verified = False
    if phone:
        key = phone_key(phone)
        verified = any(
            o["product_id"] == product_id
            and o["status"] != "Cancelled"
            and phone_key(o["customer_phone"]) == key
            for o in load_orders()
        )

    try:
        with db_lock():
            df = read_reviews_df()
            next_id = int(df["review_id"].max()) + 1 if not df.empty else 1
            row = pd.DataFrame([{
                "review_id": next_id,
                "product_id": product_id,
                "reviewer_name": reviewer_name,
                "rating": rating,
                "title": title or f"{rating}-Star Review",
                "comment": comment,
                "created_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
                "verified_purchase": verified,
            }])
            write_excel_atomic(pd.concat([df, row], ignore_index=True), REVIEWS_EXCEL)
    except (PermissionError, TimeoutError):
        flash("The store is busy right now. Please try again in a few seconds.", "danger")
        return redirect(url_for("product_detail", product_id=product_id))

    rate_add("review", client_ip())
    log_activity("customer", reviewer_name, "ADD_REVIEW", f"Reviewed Product #{product_id} ({rating}/5)")
    flash("Thank you! Your rating and review have been published.", "success")
    return redirect(url_for("product_detail", product_id=product_id) + "#customer-reviews")


# ==================== CART & CHECKOUT ====================

def _get_cart() -> dict:
    cart = session.get("cart", {})
    return cart if isinstance(cart, dict) else {}


def _build_cart_lines():
    product_map = {p["id"]: p for p in load_storefront_products()}
    lines, total, has_issues = [], 0.0, False
    for key, qty in _get_cart().items():
        pid_part, _, size = str(key).partition("::")
        product = product_map.get(safe_int(pid_part, 0))
        if not product:
            continue
        size = size or "Standard"
        qty = min(max(1, safe_int(qty, 1)), MAX_QTY_PER_ITEM)
        available = product["quantity"]
        problem = None
        if size not in (split_csv(product["sizes"]) or ["Standard"]):
            problem = "This option is no longer available."
        elif available <= 0:
            problem = "Out of stock."
        elif qty > available:
            problem = f"Only {available} left in stock."
        subtotal = round(product["price"] * qty, 2)
        if problem:
            has_issues = True
        else:
            total += subtotal
        lines.append({
            "cart_key": key, "id": product["id"], "name": product["name"], "size": size,
            "price": product["price"], "quantity": qty, "max_stock": min(available, MAX_QTY_PER_ITEM),
            "image": first_image(product), "subtotal": subtotal, "problem": problem,
        })
    return lines, round(total, 2), has_issues


@app.route("/cart")
def view_cart():
    lines, total, has_issues = _build_cart_lines()
    return render_template("cart.html", cart_items=lines, total_amount=total, has_issues=has_issues)


@app.route("/cart/add/<int:product_id>", methods=["POST"])
def add_to_cart(product_id):
    product = next((p for p in load_storefront_products() if p["id"] == product_id), None)
    if not product or product["quantity"] <= 0:
        flash("Sorry, this product is currently out of stock.", "danger")
        return redirect_back("product_listing")

    sizes = split_csv(product["sizes"]) or ["Standard"]
    size = clean_text(request.form.get("size"), 40) or sizes[0]
    if size not in sizes:
        flash("Please choose a valid option for this product.", "warning")
        return redirect_back("product_listing")

    cart = _get_cart()
    cart_key = f"{product_id}::{size}"
    if cart_key not in cart and len(cart) >= MAX_CART_LINES:
        flash(f"Your cart can hold up to {MAX_CART_LINES} different items.", "warning")
        return redirect(url_for("view_cart"))

    qty = max(1, safe_int(request.form.get("quantity"), 1))
    new_qty = min(product["quantity"], MAX_QTY_PER_ITEM, safe_int(cart.get(cart_key, 0), 0) + qty)
    cart[cart_key] = new_qty
    session["cart"] = cart
    if new_qty >= min(product["quantity"], MAX_QTY_PER_ITEM):
        flash(f"Added {product['name']} ({size}). Maximum available quantity is in your cart.", "info")
    else:
        flash(f"Added {product['name']} ({size}) to your Gj02Mart Cart!", "success")
    return redirect_back("view_cart")


@app.route("/cart/update", methods=["POST"])
def update_cart():
    cart = _get_cart()
    key = request.form.get("cart_key", "")
    if key in cart:
        qty = safe_int(request.form.get("quantity"), 1)
        if qty <= 0:
            cart.pop(key)
        else:
            product = next((p for p in load_storefront_products() if p["id"] == safe_int(key.split("::")[0], 0)), None)
            limit = min(product["quantity"], MAX_QTY_PER_ITEM) if product else 1
            cart[key] = max(1, min(qty, max(limit, 1)))
        session["cart"] = cart
        flash("Cart updated.", "success")
    return redirect(url_for("view_cart"))


@app.route("/cart/remove", methods=["POST"])
def remove_from_cart():
    cart = _get_cart()
    cart.pop(request.form.get("cart_key", ""), None)
    session["cart"] = cart
    flash("Item removed from cart.", "info")
    return redirect(url_for("view_cart"))


@app.route("/cart/clear", methods=["POST"])
def clear_cart():
    session.pop("cart", None)
    flash("Your cart has been cleared.", "info")
    return redirect(url_for("view_cart"))


@app.route("/checkout", methods=["POST"])
def checkout():
    name = clean_text(request.form.get("customer_name"), 80)
    phone = normalize_phone(request.form.get("customer_phone"))
    address = clean_text(request.form.get("customer_address"), 400)

    if len(name) < 2:
        flash("Please enter your full name.", "warning")
    elif not phone:
        flash("Enter a valid 10-digit Indian mobile number (starting with 6-9).", "warning")
    elif len(address) < 15 or not re.search(r"\b\d{6}\b", address):
        flash("Enter your full delivery address including the 6-digit pincode.", "warning")
    elif rate_count("checkout", client_ip(), 3600) >= 15:
        flash("Too many orders from this device. Please try again later.", "danger")
    else:
        cart = _get_cart()
        if not cart:
            flash("Your cart is empty.", "warning")
            return redirect(url_for("view_cart"))
        return _place_order(cart, name, phone, address)
    return redirect(url_for("view_cart"))


def _place_order(cart: dict, name: str, phone: str, address: str):
    try:
        with db_lock():
            df_products = read_products_df()
            df_orders = read_orders_df()
            disabled = {v["vendor_id"] for v in load_vendors() if not v["active"]}

            new_rows, grand_total = [], 0.0
            order_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            next_order_id = max(int(df_orders["order_id"].max()) if not df_orders.empty else 0, 1000) + 1

            for key, qty in cart.items():
                pid_part, _, size = str(key).partition("::")
                size = size or "Standard"
                qty = min(max(1, safe_int(qty, 1)), MAX_QTY_PER_ITEM)
                match = df_products[df_products["id"] == safe_int(pid_part, 0)]
                if match.empty or str(match.iloc[0]["vendor_id"]) in disabled:
                    flash("An item in your cart is no longer available. Please review your cart.", "danger")
                    return redirect(url_for("view_cart"))
                idx = match.index[0]
                pname = str(df_products.at[idx, "name"])
                if size not in (split_csv(df_products.at[idx, "sizes"]) or ["Standard"]):
                    flash(f"The option '{size}' is no longer available for {pname}.", "danger")
                    return redirect(url_for("view_cart"))
                stock = int(df_products.at[idx, "quantity"])
                if stock < qty:
                    flash(f"Insufficient stock for {pname}. Available: {stock}", "danger")
                    return redirect(url_for("view_cart"))

                df_products.at[idx, "quantity"] = stock - qty
                unit_price = float(df_products.at[idx, "price"])
                subtotal = round(unit_price * qty, 2)
                grand_total += subtotal
                new_rows.append({
                    "order_id": next_order_id, "order_date": order_time,
                    "customer_name": name, "customer_phone": phone, "customer_address": address,
                    "vendor_id": str(df_products.at[idx, "vendor_id"]),
                    "product_id": int(df_products.at[idx, "id"]), "product_name": pname,
                    "size": size, "quantity": qty, "unit_price": unit_price,
                    "subtotal": subtotal, "status": "Placed",
                })

            if not new_rows:
                flash("No valid items in your cart to checkout.", "warning")
                return redirect(url_for("view_cart"))

            write_excel_atomic(df_products, PRODUCTS_EXCEL)
            write_excel_atomic(pd.concat([df_orders, pd.DataFrame(new_rows)], ignore_index=True), ORDERS_EXCEL)

        rate_add("checkout", client_ip())
        log_activity("customer", phone, "ORDER_PLACED",
                     f"Order #{next_order_id} placed by {name} (Total: Rs.{grand_total:.2f})")
        session.pop("cart", None)
        session["last_order"] = {
            "order_id": next_order_id, "name": name, "phone": phone,
            "address": address, "total": round(grand_total, 2),
        }
        return redirect(url_for("order_success"))
    except (PermissionError, TimeoutError):
        flash("The store is busy right now. Please try again in a few seconds.", "danger")
        return redirect(url_for("view_cart"))


@app.route("/order/success")
def order_success():
    info = session.get("last_order")
    if not info:
        return redirect(url_for("home"))
    return render_template("order_success.html", **info)


# ==================== ORDER TRACKING & CUSTOMER CANCELLATION ====================

def _render_tracking(phone_raw: str):
    phone = normalize_phone(phone_raw)
    ctx = {"phone_input": phone_raw, "orders": [], "searched": True}

    if rate_count("lookup", client_ip(), 600) >= 20:
        flash("Too many lookups. Please wait a few minutes and try again.", "danger")
        return render_template("track_order.html", status_flow=STATUS_FLOW, **{**ctx, "searched": False})
    rate_add("lookup", client_ip())

    if phone:
        key = phone_key(phone)
        matching_rows = [o for o in load_orders() if phone_key(o["customer_phone"]) == key]

        grouped = {}
        for row in matching_rows:
            oid = row["order_id"]
            grouped.setdefault(oid, []).append(row)

        orders_list = []
        for oid in sorted(grouped.keys(), reverse=True):
            lines = grouped[oid]
            orders_list.append({
                "order_id": oid,
                "date": lines[0]["order_date"],
                "customer_name": lines[0]["customer_name"],
                "address": lines[0]["customer_address"],
                "phone": phone,
                "lines": lines,
                "total": round(sum(o["subtotal"] for o in lines if o["status"] != "Cancelled"), 2),
                "can_cancel": any(o["status"] in CUSTOMER_CANCELLABLE for o in lines),
            })
        ctx["orders"] = orders_list

    return render_template("track_order.html", status_flow=STATUS_FLOW, **ctx)


@app.route("/track", methods=["GET", "POST"])
def track_order():
    if request.method == "POST":
        return _render_tracking(request.form.get("phone", ""))
    return render_template(
        "track_order.html",
        orders=[],
        searched=False,
        phone_input="",
        status_flow=STATUS_FLOW,
    )


@app.route("/track/cancel", methods=["POST"])
def cancel_customer_order():
    order_id = safe_int(request.form.get("order_id"), 0)
    phone_raw = request.form.get("phone", "")
    phone = normalize_phone(phone_raw)
    if not order_id or not phone:
        flash("Order not found.", "danger")
        return redirect(url_for("track_order"))

    try:
        with db_lock():
            df_orders = read_orders_df()
            mine = (df_orders["order_id"] == order_id) & (
                df_orders["customer_phone"].map(phone_key) == phone_key(phone))
            if not mine.any():
                flash("Order not found or details did not match.", "danger")
                return redirect(url_for("track_order"))

            cancellable = mine & df_orders["status"].isin(CUSTOMER_CANCELLABLE)
            if not cancellable.any():
                flash("This order can no longer be cancelled (already shipped, delivered or cancelled).", "info")
            else:
                df_products = read_products_df()
                for row in df_orders[cancellable].to_dict(orient="records"):
                    idx = df_products.index[df_products["id"] == int(row["product_id"])]
                    if len(idx):
                        df_products.at[idx[0], "quantity"] += int(row["quantity"])
                df_orders.loc[cancellable, "status"] = "Cancelled"
                write_excel_atomic(df_products, PRODUCTS_EXCEL)
                write_excel_atomic(df_orders, ORDERS_EXCEL)
                kept = int((mine & ~cancellable & (df_orders["status"] != "Cancelled")).sum())
                log_activity("customer", phone, "ORDER_CANCELLED", f"Order #{order_id} cancelled by customer")
                flash(f"Order #{order_id} cancelled and stock restored."
                      + (f" {kept} item(s) already shipped/delivered were not cancelled." if kept else ""), "success")
    except (PermissionError, TimeoutError):
        flash("The store is busy right now. Please try again in a few seconds.", "danger")
    return _render_tracking(phone)


# ==================== AUTHENTICATION ====================

def _start_session(role: str, **extra):
    cart_backup = session.get("cart", {})
    session.clear()
    session["cart"] = cart_backup
    session.permanent = True
    session["role"] = role
    session["login_timestamp"] = datetime.now().timestamp()
    session.update(extra)


def _authenticate_user(username: str, password: str, portal_mode: str = "any"):
    super_user_ok = hmac.compare_digest(username.encode(), SUPER_ADMIN_USER.encode())
    super_pass_ok = check_password_hash(SUPER_ADMIN_HASH, password)
    if portal_mode in {"any", "super"} and super_user_ok and super_pass_ok:
        _start_session("super_admin", username=username)
        log_activity("super_admin", username, "LOGIN", "Super Admin signed in")
        return "super_admin"

    vendor = next((v for v in load_vendors() if v["username"] == username), None)
    stored = vendor["password"] if vendor else DUMMY_HASH
    password_ok = check_password_hash(stored, password) if is_hashed(stored) else False
    if vendor and password_ok:
        if not vendor["active"]:
            return "disabled"
        _start_session("vendor", vendor_id=vendor["vendor_id"], shop_name=vendor["shop_name"], username=vendor["username"])
        log_activity("vendor", vendor["vendor_id"], "LOGIN", f"Vendor '{vendor['shop_name']}' signed in")
        return "vendor"
    return None


def _handle_login(portal_mode: str, endpoint: str, title: str, vendor_only: bool):
    if request.method == "POST":
        username = clean_text(request.form.get("username"), 60)
        password = request.form.get("password", "")[:200]
        ip = client_ip()
        user_key = f"{ip}|{username.lower()}"

        if rate_count("login_user", user_key, 600) >= 5 or rate_count("login_ip", ip, 600) >= 20:
            flash("Too many failed attempts. Please wait 10 minutes and try again.", "danger")
            return redirect(url_for(endpoint))

        result = _authenticate_user(username, password, portal_mode)
        if result == "super_admin":
            rate_reset("login_user", user_key)
            flash("Welcome Super Admin! Session valid for 24 hours.", "success")
            return redirect(url_for("super_admin_dashboard"))
        if result == "vendor":
            rate_reset("login_user", user_key)
            flash(f"Welcome {session.get('shop_name')}! Session valid for 24 hours.", "success")
            return redirect(url_for("vendor_dashboard"))
        if result == "disabled":
            flash("Your seller account is disabled. Contact the Gj02Mart administrator.", "danger")
            return redirect(url_for(endpoint))

        rate_add("login_user", user_key)
        rate_add("login_ip", ip)
        log_activity("security", ip, "LOGIN_FAILED", f"Failed sign-in for '{username}'")
        flash("Invalid username or password.", "danger")
        return redirect(url_for(endpoint))

    role = session.get("role")
    if role == "super_admin":
        return redirect(url_for("super_admin_dashboard"))
    if role == "vendor":
        return redirect(url_for("vendor_dashboard"))
    return render_template("login.html", login_title=title, post_url=url_for(endpoint))


@app.route("/admin_login", methods=["GET", "POST"])
def admin_login():
    return _handle_login("any", "admin_login", "Gj02Mart Seller & Admin Sign-In", False)


@app.route("/vendor/login", methods=["GET", "POST"])
def vendor_login():
    return _handle_login("vendor_only", "vendor_login", "Gj02Mart Seller Central Login", True)


@app.route("/admin/logout", methods=["POST"])
def admin_logout():
    role = session.get("role", "user")
    actor = session.get("vendor_id") or session.get("username", "unknown")
    if role in {"super_admin", "vendor"}:
        log_activity(role, actor, "LOGOUT", f"{actor} logged out")
    session.clear()
    flash("You have been logged out.", "info")
    return redirect(url_for("vendor_login" if role == "vendor" else "admin_login"))


@app.route("/vendor/password", methods=["GET", "POST"])
@vendor_required
def change_password():
    if request.method == "POST":
        current = request.form.get("current_password", "")
        new_pw = request.form.get("new_password", "")
        confirm = request.form.get("confirm_password", "")
        error = None
        if new_pw != confirm:
            error = "New password and confirmation do not match."
        else:
            error = validate_new_password(new_pw)

        if not error:
            try:
                with db_lock():
                    df = read_vendors_df()
                    idx = df.index[df["vendor_id"] == session.get("vendor_id")]
                    if not len(idx) or not check_password_hash(df.at[idx[0], "password"], current):
                        error = "Your current password is incorrect."
                    else:
                        df.at[idx[0], "password"] = generate_password_hash(new_pw)
                        write_excel_atomic(df, VENDORS_EXCEL)
            except (PermissionError, TimeoutError):
                error = "The store is busy right now. Please try again."

        if error:
            flash(error, "danger")
            return redirect(url_for("change_password"))
        log_activity("vendor", session.get("vendor_id"), "PASSWORD_CHANGED", "Seller changed their password")
        flash("Password updated successfully.", "success")
        return redirect(url_for("vendor_dashboard"))
    return render_template("change_password.html")


# ==================== SUPER ADMIN ====================

@app.route("/super-admin")
@super_admin_required
def super_admin_dashboard():
    products, vendors, orders = load_products(), public_vendors(), load_orders()
    orders.sort(key=lambda o: o["order_id"], reverse=True)

    cancelled = [o for o in orders if o["status"] == "Cancelled"]
    active = [o for o in orders if o["status"] != "Cancelled"]
    stats = {
        "total_products": len(products),
        "total_stock_units": sum(p["quantity"] for p in products),
        "total_orders": len(orders),
        "active_orders_count": len(active),
        "cancelled_orders_count": len(cancelled),
        "gross_revenue": round(sum(o["subtotal"] for o in orders), 2),
        "cancelled_amount": round(sum(o["subtotal"] for o in cancelled), 2),
        "net_revenue": round(sum(o["subtotal"] for o in active), 2),
    }

    breakdown = []
    for v in vendors:
        vid = v["vendor_id"]
        v_prods = [p for p in products if p.get("vendor_id") == vid]
        v_orders = [o for o in orders if o.get("vendor_id") == vid]
        v_active = [o for o in v_orders if o["status"] != "Cancelled"]
        v_cancelled = [o for o in v_orders if o["status"] == "Cancelled"]
        breakdown.append({
            "vendor_id": vid, "shop_name": v["shop_name"], "active": v["active"],
            "product_count": len(v_prods), "stock_units": sum(p["quantity"] for p in v_prods),
            "total_orders": len(v_orders), "active_orders": len(v_active), "cancelled_orders": len(v_cancelled),
            "cancelled_value": round(sum(o["subtotal"] for o in v_cancelled), 2),
            "net_revenue": round(sum(o["subtotal"] for o in v_active), 2),
        })

    return render_template("super_admin.html", products=products, vendors=vendors, orders=orders,
                           logs=load_logs(), stats=stats, vendor_breakdown=breakdown)


@app.route("/super-admin/create-vendor", methods=["POST"])
@super_admin_required
def create_vendor():
    shop_name = clean_text(request.form.get("shop_name"), 80)
    username = clean_text(request.form.get("username"), 30)
    password = request.form.get("password", "")

    error = None
    if len(shop_name) < 2:
        error = "Shop name is required."
    elif not re.fullmatch(r"[A-Za-z0-9_.-]{4,30}", username):
        error = "Username must be 4-30 characters: letters, numbers, dot, dash or underscore."
    elif username.lower() == SUPER_ADMIN_USER.lower():
        error = "That username is reserved."
    else:
        error = validate_new_password(password)

    if not error:
        try:
            with db_lock():
                df = read_vendors_df()
                if username.lower() in df["username"].str.lower().values:
                    error = "Username already exists! Choose another login ID."
                else:
                    numbers = [safe_int(re.sub(r"\D", "", v), 0) for v in df["vendor_id"]]
                    new_id = f"VEND{(max(numbers) if numbers else 0) + 1:03d}"
                    row = pd.DataFrame([{
                        "vendor_id": new_id, "shop_name": shop_name, "username": username,
                        "password": generate_password_hash(password), "active": True,
                    }])
                    write_excel_atomic(pd.concat([df, row], ignore_index=True), VENDORS_EXCEL)
        except (PermissionError, TimeoutError):
            error = "The store is busy right now. Please try again."

    if error:
        flash(error, "danger")
    else:
        log_activity("super_admin", session.get("username"), "CREATE_VENDOR",
                     f"Created {new_id} ({shop_name}) | User: {username}")
        flash(f"Seller created! ID: {new_id} | Username: {username}. Share the password securely - it cannot be viewed again.", "success")
    return redirect(url_for("super_admin_dashboard"))


@app.route("/super-admin/toggle-vendor/<vendor_id>", methods=["POST"])
@super_admin_required
def toggle_vendor(vendor_id):
    with db_lock():
        df = read_vendors_df()
        idx = df.index[df["vendor_id"] == vendor_id]
        if len(idx):
            new_state = not bool(df.at[idx[0], "active"])
            df.at[idx[0], "active"] = new_state
            write_excel_atomic(df, VENDORS_EXCEL)
            log_activity("super_admin", session.get("username"), "TOGGLE_VENDOR", f"Set {vendor_id} active={new_state}")
            flash(f"Seller {vendor_id} is now {'active' if new_state else 'disabled'}.", "success")
        else:
            flash("Seller not found.", "warning")
    return redirect(url_for("super_admin_dashboard"))


@app.route("/super-admin/download/<file_type>")
@super_admin_required
def download_excel_file(file_type):
    targets = {
        "products": PRODUCTS_EXCEL,
        "orders": ORDERS_EXCEL,
        "vendors": VENDORS_EXCEL,
        "logs": LOGS_EXCEL,
        "reviews": REVIEWS_EXCEL,
    }
    target = targets.get(file_type)
    if not target or not os.path.exists(target):
        flash("Requested Excel file not found.", "warning")
        return redirect(url_for("super_admin_dashboard"))

    log_activity("super_admin", session.get("username"), "EXPORT", f"Downloaded {file_type}.xlsx")
    mimetype = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    if file_type == "vendors":
        df = read_vendors_df().drop(columns=["password"])
        buf = io.BytesIO()
        df.to_excel(buf, index=False)
        buf.seek(0)
        return send_file(buf, as_attachment=True, download_name="vendors.xlsx", mimetype=mimetype)
    return send_file(target, as_attachment=True, download_name=f"{file_type}.xlsx", mimetype=mimetype)


# ==================== VENDOR DASHBOARD & PRODUCT CRUD ====================

@app.route("/vendor/dashboard")
@vendor_or_super_required
def vendor_dashboard():
    if session.get("role") == "super_admin":
        return redirect(url_for("super_admin_dashboard"))

    vid = session.get("vendor_id")
    my_products = [p for p in load_products() if p.get("vendor_id") == vid]
    my_orders = sorted((o for o in load_orders() if o.get("vendor_id") == vid),
                       key=lambda o: o["order_id"], reverse=True)
    active = [o for o in my_orders if o["status"] != "Cancelled"]
    stats = {
        "total_products": len(my_products),
        "total_orders": len(my_orders),
        "cancelled_orders": len(my_orders) - len(active),
        "net_revenue": round(sum(o["subtotal"] for o in active), 2),
    }
    return render_template("vendor_admin.html", products=my_products, orders=my_orders,
                           vendor_id=vid, shop_name=session.get("shop_name"), stats=stats)


def _actor_id() -> str:
    return session.get("username") if session.get("role") == "super_admin" else session.get("vendor_id")


def _dashboard_redirect():
    return redirect(url_for("super_admin_dashboard" if session.get("role") == "super_admin" else "vendor_dashboard"))


def _parse_product_form():
    f = request.form
    price = safe_float(f.get("price"), 0.0)
    raw_mrp = safe_float(f.get("mrp"), 0.0)
    mrp = raw_mrp if raw_mrp > 0 else price

    data = {
        "name": clean_text(f.get("name"), 150),
        "brand": clean_text(f.get("brand"), 80),
        "category": clean_text(f.get("category"), 60),
        "sub_category": clean_text(f.get("sub_category"), 60),
        "sub_sub_category": clean_text(f.get("sub_sub_category"), 60),
        "mrp": mrp,
        "price": price,
        "quantity": safe_int(f.get("quantity"), -1),
        "sizes": normalize_sizes(f.get("sizes")),
        "features": clean_text(f.get("features"), 1000),
        "description": clean_text(f.get("description"), 3000),
    }
    error = None
    if not data["name"]:
        error = "Product name is required."
    elif not data["brand"]:
        error = "Brand name is required."
    elif not data["category"] or not data["sub_category"]:
        error = "Category and Sub-Category are required."
    elif not 0 < data["price"] <= 10_000_000:
        error = "Enter a valid selling price greater than 0."
    elif not data["price"] <= data["mrp"] <= 10_000_000:
        error = "MRP must be greater than or equal to the selling price."
    elif not 0 <= data["quantity"] <= 1_000_000:
        error = "Enter a valid stock quantity."
    return data, error


@app.route("/admin/product/add", methods=["POST"])
@vendor_or_super_required
def add_product():
    is_super = session.get("role") == "super_admin"
    data, error = _parse_product_form()
    if error:
        flash(error, "danger")
        return _dashboard_redirect()

    try:
        with db_lock():
            vendor_id = clean_text(request.form.get("vendor_id"), 20) if is_super else session.get("vendor_id")
            if vendor_id not in {v["vendor_id"] for v in load_vendors()}:
                flash("Please select a valid seller.", "danger")
                return _dashboard_redirect()

            images, video, skipped = save_uploaded_media(request.files.getlist("image_files"), request.files.get("video_file"))
            images += parse_media_urls(request.form.get("image_url"))
            video = video or (parse_media_urls(request.form.get("video_url"), 1) or [""])[0]

            df = read_products_df()
            next_id = int(df["id"].max()) + 1 if not df.empty else 1
            row = {
                "id": next_id, "vendor_id": vendor_id, **data,
                "image_url": ",".join(images[:MAX_IMAGES_PER_PRODUCT]) or DEFAULT_PRODUCT_IMAGE,
                "video_url": video,
                "featured": bool(is_super and request.form.get("featured") == "on"),
            }
            write_excel_atomic(pd.concat([df, pd.DataFrame([row])], ignore_index=True), PRODUCTS_EXCEL)
    except (PermissionError, TimeoutError):
        flash("The store is busy right now. Please try again.", "danger")
        return _dashboard_redirect()

    log_activity(session.get("role"), _actor_id(), "ADD_PRODUCT",
                 f"Added Product #{next_id} '{data['name']}' ({data['brand']}) for {vendor_id} (MRP: Rs.{data['mrp']:.2f}, Price: Rs.{data['price']:.2f}, Qty: {data['quantity']})")
    flash(f"Product '{data['name']}' added successfully!" + (f" ({skipped} file(s) were skipped: wrong type or too large.)" if skipped else ""),
          "warning" if skipped else "success")
    return _dashboard_redirect()


@app.route("/admin/product/edit/<int:product_id>", methods=["GET", "POST"])
@vendor_or_super_required
def edit_product(product_id):
    is_super = session.get("role") == "super_admin"
    try:
        with db_lock():
            df = read_products_df()
            match = df[df["id"] == product_id]
            if match.empty:
                abort(404)
            idx = match.index[0]
            if not is_super and str(df.at[idx, "vendor_id"]) != session.get("vendor_id"):
                flash("Unauthorized: You can only modify your own shop's products.", "danger")
                return redirect(url_for("vendor_dashboard"))

            if request.method == "GET":
                return render_template("edit_product.html", product=match.iloc[0].to_dict())

            data, error = _parse_product_form()
            if error:
                flash(error, "danger")
                return redirect(url_for("edit_product", product_id=product_id))

            old_media = split_csv(df.at[idx, "image_url"]) + split_csv(df.at[idx, "video_url"])
            kept = parse_media_urls(request.form.get("image_url"))
            new_imgs, new_video, skipped = save_uploaded_media(request.files.getlist("image_files"), request.files.get("video_file"))
            images = (kept + new_imgs)[:MAX_IMAGES_PER_PRODUCT]
            video = new_video or (parse_media_urls(request.form.get("video_url"), 1) or [""])[0]

            for key, value in data.items():
                df.at[idx, key] = value
            df.at[idx, "image_url"] = ",".join(images) or DEFAULT_PRODUCT_IMAGE
            df.at[idx, "video_url"] = video
            if is_super:
                df.at[idx, "featured"] = request.form.get("featured") == "on"

            write_excel_atomic(df, PRODUCTS_EXCEL)
            cleanup_orphan_media(old_media, df)
    except (PermissionError, TimeoutError):
        flash("The store is busy right now. Please try again.", "danger")
        return redirect(url_for("edit_product", product_id=product_id))

    log_activity(session.get("role"), _actor_id(), "EDIT_PRODUCT", f"Edited Product #{product_id} ('{data['name']}')")
    flash("Product updated successfully!" + (f" ({skipped} file(s) skipped: wrong type or too large.)" if skipped else ""),
          "warning" if skipped else "success")
    return _dashboard_redirect()


@app.route("/admin/product/delete/<int:product_id>", methods=["POST"])
@vendor_or_super_required
def delete_product(product_id):
    is_super = session.get("role") == "super_admin"
    try:
        with db_lock():
            df = read_products_df()
            match = df[df["id"] == product_id]
            if match.empty:
                flash("Product not found.", "warning")
                return _dashboard_redirect()
            if not is_super and str(match.iloc[0]["vendor_id"]) != session.get("vendor_id"):
                flash("Unauthorized: You cannot delete another seller's product.", "danger")
                return redirect(url_for("vendor_dashboard"))

            name = match.iloc[0]["name"]
            media = split_csv(match.iloc[0]["image_url"]) + split_csv(match.iloc[0]["video_url"])
            df = df[df["id"] != product_id]
            write_excel_atomic(df, PRODUCTS_EXCEL)
            cleanup_orphan_media(media, df)
    except (PermissionError, TimeoutError):
        flash("The store is busy right now. Please try again.", "danger")
        return _dashboard_redirect()

    log_activity(session.get("role"), _actor_id(), "DELETE_PRODUCT", f"Deleted Product #{product_id} ('{name}')")
    flash(f"Product #{product_id} deleted.", "success")
    return _dashboard_redirect()


@app.route("/admin/order/status/<int:order_id>/<int:product_id>", methods=["POST"])
@vendor_or_super_required
def update_order_status(order_id, product_id):
    new_status = clean_text(request.form.get("status"), 20)
    size = clean_text(request.form.get("size"), 40)
    is_super = session.get("role") == "super_admin"
    if new_status not in ALL_STATUSES:
        flash("Invalid order status.", "danger")
        return _dashboard_redirect()

    try:
        with db_lock():
            df_orders = read_orders_df()
            mask = (df_orders["order_id"] == order_id) & (df_orders["product_id"] == product_id)
            if size:
                mask &= df_orders["size"] == size
            if not is_super:
                mask &= df_orders["vendor_id"] == session.get("vendor_id")

            if not mask.any():
                flash("Order not found.", "warning")
                return _dashboard_redirect()

            editable = mask & ~df_orders["status"].isin(TERMINAL_STATUSES)
            if not editable.any():
                flash("Delivered or cancelled orders are locked and cannot be changed.", "warning")
                return _dashboard_redirect()

            current = df_orders[editable].iloc[0]["status"]
            if (not is_super and new_status != "Cancelled" and current in STATUS_FLOW
                    and STATUS_FLOW.index(new_status) < STATUS_FLOW.index(current)):
                flash("Order status can only move forward.", "warning")
                return _dashboard_redirect()

            if new_status == "Cancelled":
                df_products = read_products_df()
                for row in df_orders[editable].to_dict(orient="records"):
                    idx = df_products.index[df_products["id"] == int(row["product_id"])]
                    if len(idx):
                        df_products.at[idx[0], "quantity"] += int(row["quantity"])
                write_excel_atomic(df_products, PRODUCTS_EXCEL)

            df_orders.loc[editable, "status"] = new_status
            write_excel_atomic(df_orders, ORDERS_EXCEL)
    except (PermissionError, TimeoutError):
        flash("The store is busy right now. Please try again.", "danger")
        return _dashboard_redirect()

    log_activity(session.get("role"), _actor_id(), "ORDER_STATUS", f"Order #{order_id} (Product #{product_id}) -> {new_status}")
    flash(f"Order #{order_id} status updated to {new_status}." + (" Stock restored." if new_status == "Cancelled" else ""), "success")
    return _dashboard_redirect()


# ==================== REGISTER OPTIONAL 3D VIRTUAL TRY-ON BLUEPRINT ====================

try:
    from virtual_tryon import tryon_bp, configure_tryon
    configure_tryon(load_storefront_products, first_image, split_csv)
    app.register_blueprint(tryon_bp)
except ImportError as exc:
    app.logger.warning(f"3D Virtual Try-On blueprint not loaded: {exc}")


if __name__ == "__main__":
    app.run(
        host=os.environ.get("HOST", "127.0.0.1"),
            port=int(os.environ.get("PORT", "5000")),
        debug=os.environ.get("FLASK_DEBUG") == "1" and not IS_PRODUCTION,
    )
# GjMart – what changed

## Bugs fixed
- Broken fallback image (a markdown link was pasted into the URL) in home / products / product detail.
- Quick "Add to Cart" buttons sent no size → now default to the product's first option; invalid sizes are rejected.
- Admin/seller cancelling an order now restores stock; Cancelled/Delivered orders are locked.
- Status change only affects the chosen size (was updating every size of that product in the order).
- Products of a disabled seller are hidden and cannot be bought; a disabled seller is logged out immediately.
- Blank product names, zero/negative prices, and invalid phone numbers are now rejected server-side.
- Vendor IDs no longer collide after deletions; relative-path bug in setup_excel.py fixed.

## Security
- CSRF token on every POST form; logout is POST-only.
- No hardcoded secrets (SECRET_KEY / admin password come from env or are generated once).
- Seller passwords hashed (old plaintext ones are migrated automatically); vendors export has no passwords.
- Login throttling (5 fails / 10 min per user+IP, 20 per IP); checkout and order-lookup rate limits.
- Order tracking requires order number AND mobile (previously phone alone exposed/cancelled anyone's orders).
- Uploads verified by file signature, size-capped, renamed randomly; orphan files cleaned up on edit/delete.
- Excel formula injection neutralised; image/video URLs must be http(s) or local uploads.
- CSP, nosniff, frame, referrer & permissions headers; no-store on private pages; Secure/HttpOnly/SameSite cookies.
- File-lock around every Excel read-modify-write (safe with multiple gunicorn workers); daily backups (14 days).

## New logic & templates
- track_order.html – secure order tracking with progress steps + cancel unshipped items.
- change_password.html – sellers can change their own password.
- error.html – branded 400/403/404/405/413/500 pages.
- Cart quantity update, stock warnings, checkout blocked until cart issues are resolved.
- Product listing: pagination, price filter, sub-sub-category sidebar, multi-word search, in-stock first.
- Excel files cached by modification time (no more re-reading products.xlsx on every request).
- /healthz endpoint.

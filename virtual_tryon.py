"""Gj02Mart Virtual Try-On / Outfit Studio blueprint.

Uses the real storefront catalogue (products.xlsx) and the existing cart + checkout.
Products are sorted into slots (mask / t-shirt / pant / shoes) by keywords found in
their category, sub-category, sub-sub-category and name.
"""
import re
import sys
from flask import Blueprint, render_template, current_app

tryon_bp = Blueprint("tryon", __name__)
_deps = {}

# (slot key, tab label, keywords). Checked in this order.
SLOTS = [
    ("top", "T-Shirts", ["t-?shirt", "tee", "shirt", "hoodie", "jacket", "sweatshirt", "sweater", "kurta", "top"]),
    ("bottom", "Pants", ["pant", "jeans", "trouser", "shorts", "jogger", "chino", "legging", "track ?pant", "bermuda"]),
    ("shoes", "Shoes", ["shoe", "sneaker", "sandal", "slipper", "flip ?flop", "boot", "loafer", "sports shoe"]),
    ("mask", "Masks", ["mask", "balaclava", "face cover"]),
]
_CHECK_ORDER = ["mask", "shoes", "top", "bottom"]
_PATTERNS = {k: re.compile(r"\b(?:%s)s?\b" % "|".join(kws), re.I) for k, _l, kws in SLOTS}

COLORS = {"black": "#222", "white": "#eee", "red": "#d33", "blue": "#2a4d8f", "green": "#2e9e44", "yellow": "#f2c200",
          "orange": "#e8590c", "pink": "#e75b9b", "purple": "#7a3fc0", "grey": "#777", "gray": "#777", "brown": "#7a4a2a",
          "navy": "#1b2a52", "teal": "#19b5a5", "maroon": "#6d1f2e", "beige": "#d8c3a0", "camo": "#556b2f"}
FALLBACK = ["#8a3ffc", "#19b5a5", "#e8590c", "#2a4d8f", "#d33", "#2e9e44"]


def configure_tryon(load_storefront_products, first_image, split_csv):
    _deps.update(load=load_storefront_products, image=first_image, split=split_csv)


def _dep(key, name):
    """Helper from configure_tryon(), or looked up in the running app module (works with an unpatched app.py)."""
    if key in _deps:
        return _deps[key]
    for mod in ("__main__", "app"):
        fn = getattr(sys.modules.get(mod), name, None)
        if callable(fn):
            _deps[key] = fn
            return fn
    raise RuntimeError("Try-on could not find %s in app.py" % name)


def _clean(v):
    return "" if v is None or (isinstance(v, float) and v != v) else v


def _slot_for(p):
    """Category fields win over the product name; first matching slot is used."""
    for text in (" ".join(str(p.get(k) or "") for k in ("category", "sub_category", "sub_sub_category")), str(p.get("name") or "")):
        for key in _CHECK_ORDER:
            if _PATTERNS[key].search(text):
                return key
    return None


def _color_for(p):
    name = str(p.get("name") or "").lower()
    for word, hexv in COLORS.items():
        if word in name:
            return hexv, True
    return FALLBACK[int(p["id"]) % len(FALLBACK)], False


@tryon_bp.route("/virtual-tryon")
def tryon_page():
    load, image, split = _dep("load", "load_storefront_products"), _dep("image", "first_image"), _dep("split", "split_csv")
    items = {k: [] for k, _l, _k in SLOTS}
    for p in load():
        try:
            p = {k: _clean(v) for k, v in p.items()}
            slot = _slot_for(p)
            if not slot or float(p.get("quantity") or 0) <= 0:
                continue
            items[slot].append({
                "id": int(p["id"]), "name": str(p["name"]), "brand": str(p.get("brand") or ""),
                "price": float(p["price"]), "mrp": float(p.get("mrp") or 0),
                "image": image(p), "color": _color_for(p)[0], "named": _color_for(p)[1],
                "sizes": split(str(p.get("sizes") or "")) or ["Standard"],
            })
        except Exception as exc:  # one bad product row must not break the page
            current_app.logger.warning("Try-on skipped product %r: %s", p.get("id"), exc)
    slots = [{"key": k, "label": l, "count": len(items[k])} for k, l, _kw in SLOTS]
    return render_template("tryon.html", slots=slots, items=items)
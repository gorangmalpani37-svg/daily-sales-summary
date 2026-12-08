"""Brand and product-type trees, today and month to date, down to each product.

  brand_table: Brand -> Sub-brand -> product
  type_table:  Category -> pack size -> product
               (Hair Care: Category -> Shampoo / Conditioner ... -> pack size -> product;
                Hair Color: Category -> Unidose / Small pack / Standard pack -> shade)

Same rows as every other number: GT Retail + GT Wholesale, GT Selective left out.
Outlets = distinct Purchase Point per distributor, summed across distributors (the ECO rule),
so on a product row it is that product's distribution.
"""
import re
from collections import defaultdict

import sales_core as B

KEYS = ("today_pcs", "today_val", "mtd_pcs", "mtd_val", "outlets")
BLANK = "(blank)"
HAIR_CARE = "Hair Care"
HAIR_COLOR = "Hair Color"
HAIR_TYPES = [
    ("Shampoo", re.compile(r"\b(SHMP|SHAMPOO|SHP|SH)\b", re.I)),
    ("Conditioner", re.compile(r"\b(CDR|COND|CD|CONDITIONER)\b", re.I)),
    ("Hair mask", re.compile(r"\b(MASQ|MASK)\b", re.I)),
    ("Hair serum", re.compile(r"\bSERUM\b", re.I)),
    ("Hair oil", re.compile(r"\bOIL\b", re.I)),
]
OTHER_HAIR = "Other hair care"
SIZE = re.compile(r"(\d+(?:\.\d+)?)\s*-?\s*(ml|gms|gm|g)\b", re.I)
NO_SIZE = "Size not in name"


def _txt(r, col):
    return B.norm(r.get(col)) or BLANK


def _names(r):
    return B.norm(r.get("Item")), B.norm(r.get("Item Lot"))


def product_type(r):
    """Shampoo / Conditioner / ... for a Hair Care row, None for any other category."""
    if B.norm(r.get("Category")) != HAIR_CARE:
        return None
    name = " ".join(_names(r))
    for label, rx in HAIR_TYPES:
        if rx.search(name):
            return label
    return OTHER_HAIR


def pack_size(r):
    """'175 ml', '23 g' from the product name; hair colour by pack style (shades carry no size)."""
    item, lot = _names(r)
    if B.norm(r.get("Category")) == HAIR_COLOR:
        both = f"{item} {lot}".upper()
        if "UNIDOSE" in both:
            return "Unidose"
        if re.search(r"SMALL\s*-?\s*P(AC)?K|SMALLPK|\bMINI\b", both):
            return "Small pack"
        return "Standard pack"
    for text in (item, lot):
        m = SIZE.search(text)
        if m:
            n = float(m.group(1))
            unit = "ml" if m.group(2).lower() == "ml" else "g"
            return f"{int(n) if n.is_integer() else n} {unit}"
    return NO_SIZE


def product_name(r):
    item, lot = _names(r)
    return (item or lot or BLANK).rstrip(". ") or BLANK


def _tree(tabs, rd, path_fn):
    start = rd.replace(day=1)
    num = defaultdict(lambda: defaultdict(lambda: [0.0, 0.0, 0.0, 0.0]))  # path -> code -> today pcs/val, mtd pcs/val
    shops = defaultdict(lambda: defaultdict(set))
    leaves = set()
    for t in tabs:
        code = t["code"]
        for r in t["rows"]:
            d = r["_date"]
            if B.norm(r.get("Channel")) not in B.CHANNELS or not d or not (start <= d <= rd):
                continue
            path = tuple(p for p in path_fn(r) if p)
            leaves.add(path)
            q, v, pp = float(r.get("Quantity") or 0), float(r.get("CLP") or 0), B.norm(r.get("Purchase Point"))
            for k in [()] + [path[: i + 1] for i in range(len(path))]:
                a = num[k][code]
                a[2] += q
                a[3] += v
                if d == rd:
                    a[0] += q
                    a[1] += v
                if pp:
                    shops[k][code].add(pp)

    def row(k):
        by = {code: {"today_pcs": round(a[0], 2), "today_val": round(a[1], 2), "mtd_pcs": round(a[2], 2),
                     "mtd_val": round(a[3], 2), "outlets": len(shops[k][code])} for code, a in num[k].items()}
        out = {"level": "total" if not k else "group" if len(k) == 1 else "child",
               "depth": max(0, len(k) - 1), "path": list(k), "group": k[0] if k else "",
               "name": k[-1] if k else "Total", "leaf": k in leaves, "by": by}
        for key in KEYS:
            out[key] = round(sum(b[key] for b in by.values()), 2)
        return out

    rows = {k: row(k) for k in num}
    kids = defaultdict(list)
    for k in rows:
        if k:
            kids[k[:-1]].append(k)
    out = []

    def walk(k):
        for c in sorted(kids[k], key=lambda c: (-rows[c]["mtd_val"], c[-1])):
            rows[c]["has_kids"] = bool(kids[c])
            out.append(rows[c])
            walk(c)

    walk(())
    if () in rows:
        rows[()]["has_kids"] = False
        out.append(rows[()])
    return out


def brand_table(tabs, rd):
    return _tree(tabs, rd, lambda r: (_txt(r, "Brand"), _txt(r, "Sub-Brand"), product_name(r)))


def type_table(tabs, rd):
    return _tree(tabs, rd, lambda r: (_txt(r, "Category"), product_type(r), pack_size(r), product_name(r)))

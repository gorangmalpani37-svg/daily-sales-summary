"""Brand -> sub-brand and category -> product-type tables, today and month to date.

Same rows as every other number: GT Retail + GT Wholesale, GT Selective left out.
Outlets = distinct Purchase Point per distributor, summed across distributors (the ECO rule).
Hair Care mixes shampoo, conditioner, mask and serum, so it is split by the product name.
"""
import re
from collections import defaultdict

import sales_core as B

KEYS = ("today_pcs", "today_val", "mtd_pcs", "mtd_val", "outlets")
BLANK = "(blank)"
HAIR_CARE = "Hair Care"
HAIR_TYPES = [
    ("Shampoo", re.compile(r"\b(SHMP|SHAMPOO|SHP|SH)\b", re.I)),
    ("Conditioner", re.compile(r"\b(CDR|COND|CD|CONDITIONER)\b", re.I)),
    ("Hair mask", re.compile(r"\b(MASQ|MASK)\b", re.I)),
    ("Hair serum", re.compile(r"\bSERUM\b", re.I)),
    ("Hair oil", re.compile(r"\bOIL\b", re.I)),
]
OTHER_HAIR = "Other hair care"


def _txt(r, col):
    return B.norm(r.get(col)) or BLANK


def product_type(r):
    """Shampoo / Conditioner / ... for a Hair Care row, None for any other category."""
    if B.norm(r.get("Category")) != HAIR_CARE:
        return None
    name = f'{B.norm(r.get("Item"))} {B.norm(r.get("Item Lot"))}'
    for label, rx in HAIR_TYPES:
        if rx.search(name):
            return label
    return OTHER_HAIR


def _table(tabs, rd, group_fn, child_fn):
    start = rd.replace(day=1)
    num = defaultdict(lambda: defaultdict(lambda: [0.0, 0.0, 0.0, 0.0]))  # key -> code -> today pcs/val, mtd pcs/val
    shops = defaultdict(lambda: defaultdict(set))  # key -> code -> outlets
    for t in tabs:
        code = t["code"]
        for r in t["rows"]:
            d = r["_date"]
            if B.norm(r.get("Channel")) not in B.CHANNELS or not d or not (start <= d <= rd):
                continue
            g, c = group_fn(r), child_fn(r)
            keys = [("group", g, g), ("total", "", "Total")] + ([("child", g, c)] if c else [])
            q, v, pp = float(r.get("Quantity") or 0), float(r.get("CLP") or 0), B.norm(r.get("Purchase Point"))
            for k in keys:
                a = num[k][code]
                a[2] += q
                a[3] += v
                if d == rd:
                    a[0] += q
                    a[1] += v
                if pp:
                    shops[k][code].add(pp)

    def row(k):
        level, group, name = k
        by = {}
        for code, a in num[k].items():
            by[code] = {"today_pcs": round(a[0], 2), "today_val": round(a[1], 2), "mtd_pcs": round(a[2], 2),
                        "mtd_val": round(a[3], 2), "outlets": len(shops[k][code])}
        out = {"level": level, "group": group, "name": name, "by": by}
        for key in KEYS:
            out[key] = round(sum(b[key] for b in by.values()), 2)
        return out

    rows = []
    groups = sorted((k for k in num if k[0] == "group"), key=lambda k: -row(k)["mtd_val"])
    for gk in groups:
        rows.append(row(gk))
        kids = [row(k) for k in num if k[0] == "child" and k[1] == gk[1]]
        rows.extend(sorted(kids, key=lambda x: -x["mtd_val"]))
    if ("total", "", "Total") in num:
        rows.append(row(("total", "", "Total")))
    return rows


def brand_table(tabs, rd):
    return _table(tabs, rd, lambda r: _txt(r, "Brand"), lambda r: _txt(r, "Sub-Brand"))


def type_table(tabs, rd):
    return _table(tabs, rd, lambda r: _txt(r, "Category"), product_type)

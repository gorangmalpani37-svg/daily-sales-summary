"""Daily secondary-sales summary, the way the user builds it by hand with pivots.

Input: the CombinedSalesData xlsx downloaded from the distributor system
(one tab per distributor, line-item rows).

For each distributor tab it does what his pivot does
  (filter Channel = GT Retail + GT Wholesale, rows = PSR Name,
   values = Sum of CLP, Distinct Count of Purchase Point, Count of lines)
and fills his summary block:
  TODSEC = CLP billed on the report date
  MTD    = CLP billed this month up to the report date
  ECO    = distinct outlets (Purchase Point) billed this month
  TLSD   = lines billed this month
  DBB1/DBB2 = outlet-days billed 2+ pcs of the focus product that day (GT-Retail
           only): DBB1 Garnier Bright Complete UV 23g, DBB2 Elseve shampoo 80ml
  total  = all distributors added up (his sheet heads that column with his own name)

Usage:
  python sales_core.py "<CombinedSalesData ...xlsx>" [--date YYYY-MM-DD] [--out out.xlsx] [--gsheet]
"""
import argparse
import datetime as dt
import os
import re
import subprocess
import sys
from collections import defaultdict

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

CHANNELS = {"General Trade-Retail", "General Trade-Wholesale"}  # his pivot filter

# Real distributor codes / total-column label live in local_names.py, which is NOT published with
# the web tool; the web tool passes the same values from its settings (set_codes).
try:
    from local_names import SHORT, TOTAL_LABEL
except ImportError:
    SHORT, TOTAL_LABEL = {}, "Total"
CODES = {}  # partner name -> short code, set by the web tool; wins over SHORT


def set_codes(codes=None, total_label=None):
    """codes: {partner name (as in column A): short code}, in the column order wanted."""
    global CODES, TOTAL_LABEL
    CODES = {k.strip().upper(): v for k, v in (codes or {}).items() if v}
    if total_label:
        TOTAL_LABEL = total_label
METRICS = ["TODSEC", "MTD", "ECO", "TLSD", "DBB1", "DBB2"]

NEEDED = ["Date", "Purchase Point", "Purchase Point Code", "PSR Name", "Channel", "CLP"]

# DBB1 / DBB2, from his DBB1 and DBB2 pivot tabs (added 8 Dec 2026):
#   "MIN 2 PC PER OUTLET ON A SINGLE DATE (if PSR bills 1 pc on one day and another
#    1 pc on a different date it will not count)"
# His pivots: Channel = General Trade-Retail only, rows = Date > PSR > Outlet > Item Lot,
# value = Sum of Quantity. So the count is outlet-days (same outlet on two dates = 2)
# where the outlet was billed 2+ pieces of the focus products that day.
DBB_CHANNELS = {"General Trade-Retail"}
DBB_MIN_PCS = 2

# Bill cut (his voice note, 10 Dec 2026): "per day 9 bill banane hote hain" - a day counts when the PSR made
# 9 or more bills that day; the monthly target is a number of such days (15). The file has no bill number, so
# one bill = one outlet (Purchase Point) billed by that PSR that day. Same channels as TLSD / ECO.
BILL_MIN = 9


def bill_days(rows, n=None):
    """Days on which these rows billed n+ different outlets (n = BILL_MIN)."""
    n = BILL_MIN if n is None else n
    days = defaultdict(set)
    for r in rows:
        if r["_date"]:
            days[r["_date"]].add(norm(r.get("Purchase Point")))
    return sum(1 for outlets in days.values() if len(outlets) >= n)


def _pack_ml(text):
    m = re.search(r"(\d+(?:\.\d+)?)\s*ml", text, re.I)
    return float(m.group(1)) if m else None


def is_dbb1(r):
    """Garnier Bright Complete UV cream 23g (his DBB1 pivot: GAR BC BRI CRM UV 23g-R)."""
    lot = norm(r.get("Item Lot")).upper()
    item = norm(r.get("Item")).upper()
    return lot.startswith("GAR BC BRI CRM UV 23G") or bool(re.search(r"LIGHT COMPLETE UV 23 ?G", item))


def is_dbb2(r):
    """Elseve shampoo, small 75-85 ml pack (his DBB2 pivot: the 6 Elseve 80ml/82.5ml shampoos
    at DLS). Other distributors name the same packs differently (TR5 Shampoo 80ml.,
    Fall Repair Shampoo 80ml), so match on brand + shampoo + pack size, not on a name list."""
    if norm(r.get("Brand")).lower() != "elseve":
        return False
    lot = norm(r.get("Item Lot"))
    if not re.search(r"shmp|shampoo|\bshp\b", lot, re.I):
        return False
    ml = _pack_ml(lot)
    return ml is not None and 70 <= ml <= 85


DBB = {
    "DBB1": ("Garnier Bright Complete UV 23g", is_dbb1),
    "DBB2": ("Elseve shampoo 80ml", is_dbb2),
}
AUTO_RULES = {"uv23": is_dbb1, "elseve80": is_dbb2}


def make_dbb(spec):
    """spec: {"DBB1": {"label": str, "auto": "uv23"|"elseve80"} or {"label": str, "items": [Item Lot, ...]}}.
    Sets the module-level DBB used by summarise(); returns it."""
    global DBB
    out = {}
    for key in ("DBB1", "DBB2"):
        s = spec.get(key) or {}
        if s.get("items") is not None:  # a ticked list, even an empty one, wins over the auto rule
            items = {norm(x).upper() for x in s["items"]}
            rule = (lambda its: lambda r: norm(r.get("Item Lot")).upper() in its)(items)
        else:
            rule = AUTO_RULES.get(s.get("auto")) or (lambda r: False)
        out[key] = (s.get("label") or key, rule)
    DBB = out
    return DBB


def norm(h):
    return str(h).strip() if h is not None else ""


def to_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if v is None:
        return None
    s = str(v).strip()[:10]
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y"):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def short_code(partner):
    if partner.upper() in CODES:
        return CODES[partner.upper()]
    if partner in SHORT:
        return SHORT[partner]
    return "".join(w[0] for w in partner.split() if w[0].isalpha()).upper() or partner


def read_tabs(path):
    """Return [{name, partner, code, header, rows:[dict]}] for every data tab."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    tabs = []
    for ws in wb.worksheets:
        it = ws.iter_rows(values_only=True)
        try:
            header = [norm(h) for h in next(it)]
        except StopIteration:
            continue
        if not all(n in header for n in NEEDED):
            continue  # summary / notes tab, not a data export
        idx = {h: i for i, h in enumerate(header) if h}
        rows, col_a = [], []
        for r in it:
            if r is None or all(v is None for v in r[: len(header)]):
                continue
            d = {h: (r[i] if i < len(r) else None) for h, i in idx.items()}
            d["_date"] = to_date(d.get("Date"))
            rows.append(d)
            col_a.append(norm(r[0]))
        if not rows:
            continue
        # the col A header is sometimes typed over by hand (Punjab had a time in A1),
        # so take the distributor name from the first data cell of column A
        partner = next((v for v in col_a if v), "") or ws.title
        tabs.append({"name": ws.title, "partner": partner, "code": short_code(partner),
                     "header": header, "rows": rows})
    wb.close()
    return tabs


def summarise(tab, report_date):
    month_start = report_date.replace(day=1)
    rows = [r for r in tab["rows"] if norm(r.get("Channel")) in CHANNELS]
    mtd = [r for r in rows if r["_date"] and month_start <= r["_date"] <= report_date]
    today = [r for r in mtd if r["_date"] == report_date]
    clp = lambda rs: round(sum(float(r.get("CLP") or 0) for r in rs), 2)
    out = {
        "TODSEC": clp(today) if today else None,  # blank when nothing billed today, like his sheet
        "MTD": clp(mtd),
        "ECO": len({norm(r.get("Purchase Point")) for r in mtd}),
        "TLSD": len(mtd),
    }
    # DBB: outlet-days with 2+ pcs of the focus products, GT-Retail only (his DBB pivots)
    dbb_rows = [r for r in tab["rows"] if norm(r.get("Channel")) in DBB_CHANNELS
                and r["_date"] and month_start <= r["_date"] <= report_date]
    detail = []  # (measure, psr, date, outlet, pcs)
    for key, (_label, rule) in DBB.items():
        pcs = defaultdict(float)
        for r in dbb_rows:
            if rule(r):
                pcs[(norm(r.get("PSR Name")), r["_date"], norm(r.get("Purchase Point")))] += float(r.get("Quantity") or 0)
        hits = sorted((k, q) for k, q in pcs.items() if q >= DBB_MIN_PCS)
        out[key] = len(hits)
        detail += [(key, p, d, o, q) for (p, d, o), q in hits]
    psr = defaultdict(list)
    for r in mtd:
        psr[norm(r.get("PSR Name"))].append(r)
    by_psr = [(name, clp(rs), len({norm(r.get("Purchase Point")) for r in rs}), len(rs))
              for name, rs in sorted(psr.items(), key=lambda kv: kv[0].lower())]
    by_psr.append(("Grand Total", out["MTD"], out["ECO"], out["TLSD"]))
    # per salesman: today's sale and DBB counts (kept apart so by_psr stays his pivot's shape)
    psr_extra = {}
    for name, rs in psr.items():
        t_rs = [r for r in rs if r["_date"] == report_date]
        psr_extra[name] = {"TODSEC": clp(t_rs) if t_rs else None, "BILL": bill_days(rs),
                           **{k: sum(1 for d in detail if d[0] == k and d[1] == name) for k in DBB}}
    tab["psr_extra"], tab["dbb_detail"] = psr_extra, detail
    return out, by_psr


def order(tabs):
    known = list(CODES.values()) or list(SHORT.values())
    return sorted(tabs, key=lambda t: (known.index(t["code"]) if t["code"] in known else 99, t["code"]))


def build(path, report_date=None):
    tabs = order(read_tabs(path))
    if not tabs:
        sys.exit("No data tabs found (need columns: " + ", ".join(NEEDED) + ")")
    if report_date is None:
        report_date = max(r["_date"] for t in tabs for r in t["rows"] if r["_date"])
    for t in tabs:
        t["summary"], t["by_psr"] = summarise(t, report_date)
    return tabs, report_date


def write_xlsx(tabs, report_date, out_path):
    wb = openpyxl.Workbook()
    bold = Font(bold=True)
    head_fill = PatternFill("solid", fgColor="DDEBF7")
    s = wb.active
    s.title = "Summary"
    s["A1"] = f"Report date {report_date.isoformat()}"
    s["A1"].font = bold
    codes = [t["code"] for t in tabs]
    s.append([])
    s.append([""] + codes + [TOTAL_LABEL])
    for c in s[3]:
        c.font = bold
        c.fill = head_fill
    for m in METRICS:
        vals = [t["summary"][m] for t in tabs]
        nums = [v for v in vals if v is not None]
        total = round(sum(nums), 2) if nums else None
        s.append([m] + vals + [total])
        s.cell(s.max_row, 1).font = bold
    for row in s.iter_rows(min_row=4, max_row=5, min_col=2):
        for c in row:
            c.number_format = "#,##0.00"
    # salesman breakdown, same as his pivots
    r0 = s.max_row + 3
    s.cell(r0, 1, "By salesman (month to date, GT Retail + GT Wholesale)").font = bold
    r = r0 + 1
    for t in tabs:
        s.cell(r, 1, t["partner"]).font = bold
        r += 1
        for i, h in enumerate(["PSR Name", "Sum of CLP", "Distinct outlets (ECO)", "Lines (TLSD)"], 1):
            c = s.cell(r, i, h)
            c.font = bold
            c.fill = head_fill
        r += 1
        for name, clp, eco, lines in t["by_psr"]:
            s.cell(r, 1, name)
            s.cell(r, 2, clp).number_format = "#,##0.00"
            s.cell(r, 3, eco)
            s.cell(r, 4, lines)
            if name == "Grand Total":
                for i in range(1, 5):
                    s.cell(r, i).font = bold
            r += 1
        r += 1
    s.column_dimensions["A"].width = 34
    for col in "BCDEFGH":
        s.column_dimensions[col].width = 16
    # raw data tabs, header fixed, salesman table beside the data
    for t in tabs:
        ws = wb.create_sheet(t["name"][:31])
        header = list(t["header"])
        if header and header[0] != "Partner Account":
            header[0] = "Partner Account"
        ws.append(header)
        for c in ws[1]:
            c.font = bold
        keys = [h for h in t["header"]]
        for row in t["rows"]:
            ws.append([row.get(k) if k else None for k in keys])
        ws.freeze_panes = "A2"
        pc = len(header) + 3
        for i, h in enumerate(["PSR Name", "Sum of CLP", "Distinct Count of Purchase Point", "Count of Purchase Point Code"]):
            c = ws.cell(1, pc + i, h)
            c.font = bold
            c.fill = head_fill
        for j, (name, clp, eco, lines) in enumerate(t["by_psr"], 2):
            ws.cell(j, pc, name)
            ws.cell(j, pc + 1, clp).number_format = "#,##0.00"
            ws.cell(j, pc + 2, eco)
            ws.cell(j, pc + 3, lines)
    wb.save(out_path)


def print_summary(tabs, report_date):
    codes = [t["code"] for t in tabs]
    print(f"Report date {report_date.isoformat()}  (channels: {', '.join(sorted(CHANNELS))})")
    print(f"{'':8}" + "".join(f"{c:>14}" for c in codes + [TOTAL_LABEL]))
    for m in METRICS:
        vals = [t["summary"][m] for t in tabs]
        nums = [v for v in vals if v is not None]
        tot = round(sum(nums), 2) if nums else None
        cells = ["" if v is None else (f"{v:,.2f}" if m in ("TODSEC", "MTD") else str(v)) for v in vals + [tot]]
        print(f"{m:8}" + "".join(f"{c:>14}" for c in cells))


def upload_gsheet(xlsx_path, title):
    folder, name = os.path.split(os.path.abspath(xlsx_path))
    res = subprocess.run(
        ["gws", "drive", "files", "create", "--upload", name,
         "--upload-content-type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
         "--json", '{"name": "%s", "mimeType": "application/vnd.google-apps.spreadsheet"}' % title],
        cwd=folder, capture_output=True, text=True, shell=(os.name == "nt"))
    out = res.stdout + res.stderr
    import re
    m = re.search(r'"id":\s*"([^"]+)"', out)
    if not m:
        sys.exit("Google upload failed:\n" + out)
    return "https://docs.google.com/spreadsheets/d/" + m.group(1)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx")
    ap.add_argument("--date", help="report date YYYY-MM-DD (default: latest date in the file)")
    ap.add_argument("--out", help="output xlsx (default: next to input, '<date> sales summary.xlsx')")
    ap.add_argument("--gsheet", action="store_true", help="also upload the output as a Google Sheet")
    a = ap.parse_args()
    rd = dt.date.fromisoformat(a.date) if a.date else None
    tabs, rd = build(a.xlsx, rd)
    print_summary(tabs, rd)
    out = a.out or os.path.join(os.path.dirname(os.path.abspath(a.xlsx)), f"{rd.isoformat()} sales summary.xlsx")
    write_xlsx(tabs, rd, out)
    print("\nSaved:", out)
    if a.gsheet:
        print("Google Sheet:", upload_gsheet(out, f"Sales summary {rd.isoformat()}"))


if __name__ == "__main__":
    main()

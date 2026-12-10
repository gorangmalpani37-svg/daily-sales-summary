"""Add a formatted "Summary" tab to the CombinedSalesData download.

Writes a COPY of the file ("<name> - with Summary.xlsx") with one new first tab:
  - his Sheet1 block for every distributor (TODSEC, MTD, ECO, TLSD, DBB1, DBB2, total)
  - by salesman, day by day, and the DBB outlet-days that count
Everything else in the workbook (data tabs, his pivots, the Data Model) is copied byte
for byte, see xlsx_tab.py. Numbers are values worked out by sales_core.py.

Usage: python summary_tab.py "<CombinedSalesData ...xlsx>" [--date YYYY-MM-DD] [--out path]
"""
import argparse
import calendar
import datetime as dt
import os
import sys
import zipfile
from collections import defaultdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import sales_core as B
import xlsx_tab as X

TAB = "Summary"
PSR_TAB = "PSR Targets"
try:
    from local_names import NAMES  # real display names, not published with the web tool
except ImportError:
    NAMES = {}
NAVY, BLUE, LIGHT, BAND, GREY, GOLD, LINE = "1F3864", "2F5597", "DDEBF7", "F2F6FC", "7F7F7F", "FFF2CC", "D9D9D9"
INR = '[>=10000000]"₹"##\\,##\\,##\\,##0;[>=100000]"₹"##\\,##\\,##0;"₹"#,##0'
NCOL = 9  # columns A..I


def daily(tab, rd):
    """CLP billed per date this month, GT Retail + Wholesale (same filter as his pivots)."""
    out = defaultdict(float)
    start = rd.replace(day=1)
    for r in tab["rows"]:
        if B.norm(r.get("Channel")) in B.CHANNELS and r["_date"] and start <= r["_date"] <= rd:
            out[r["_date"]] += float(r.get("CLP") or 0)
    return out


def layout(tabs, rd, st, brands=None, types=None):
    S = X.Sheet()
    for c, w in {1: 22, 2: 48, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16, 8: 12, 9: 13}.items():
        S.widths[c] = w
    box = {s: ("thin", LINE) for s in ("left", "right", "top", "bottom")}

    def sty(**k):
        k.setdefault("border", box)
        return st.xf(**k)

    title = st.xf(size=18, bold=True, color="FFFFFF", fill=NAVY, indent=1)
    sub = st.xf(size=10, italic=True, color=GREY, indent=1)
    sect = st.xf(size=12, bold=True, color=BLUE, border={"bottom": ("medium", BLUE)})
    head = sty(size=10, bold=True, color="FFFFFF", fill=BLUE, h="center", wrap=True)
    head_l = sty(size=10, bold=True, color="FFFFFF", fill=BLUE, h="left", indent=1)
    names_s = sty(size=9, bold=True, color=NAVY, fill=LIGHT, h="center", wrap=True)
    note = st.xf(size=9, color=GREY, wrap=True, v="top", indent=1)

    def body(fill=None, fmt="General", bold=False, italic=False, color="000000", h=None, indent=0):
        return sty(fill=fill, fmt=fmt, bold=bold, italic=italic, color=color, h=h, indent=indent)

    codes = [t["code"] for t in tabs]
    sm = {t["code"]: t["summary"] for t in tabs}
    r = 1
    S.heights[r] = 36
    S.merge(r, 1, r, NCOL, "Daily Secondary Sales Summary", title)
    r = 2
    S.heights[r] = 20
    S.merge(r, 1, r, NCOL,
            f"Report date {rd:%a %d %b %Y}   ·   month to date 1 to {rd.day} {rd:%b}   ·   "
            "GT Retail + GT Wholesale (GT Selective left out)", sub)
    S.heights[3] = 8

    # ---------------- summary block (his Sheet1, all four done) ----------------
    r = 4
    S.heights[r] = 22
    S.merge(r, 1, r, NCOL, "SUMMARY", sect)
    r = 5
    S.heights[r] = 30
    S.set(r, 1, None, names_s)
    S.set(r, 2, None, names_s)
    for i, c in enumerate(codes):
        S.set(r, 3 + i, NAMES.get(c, c), names_s)
    S.set(r, 3 + len(codes), f"All {len(codes)}", names_s)
    r = 6
    S.heights[r] = 20
    S.set(r, 1, "Code", head_l)
    S.set(r, 2, "What it means", head_l)
    for i, c in enumerate(codes):
        S.set(r, 3 + i, c, head)
    tot_col = 3 + len(codes)
    S.set(r, tot_col, B.TOTAL_LABEL, head)
    meaning = {
        "TODSEC": f"Sale billed on {rd:%d %b}",
        "MTD": "Sale billed this month",
        "ECO": "Shops billed this month",
        "TLSD": "Lines billed this month",
        "DBB1": f"Outlet-days billed 2+ pcs of {B.DBB['DBB1'][0]} (GT Retail)",
        "DBB2": f"Outlet-days billed 2+ pcs of {B.DBB['DBB2'][0]} (GT Retail)",
    }
    money = {"TODSEC", "MTD"}
    for m in B.METRICS:
        r += 1
        S.heights[r] = 20
        fmt = INR if m in money else "#,##0"
        S.set(r, 1, m, body(bold=True, color=NAVY, indent=1))
        S.set(r, 2, meaning[m], body(color=GREY, indent=1))
        vals = [sm[c][m] for c in codes]
        for i, v in enumerate(vals):
            if v is None:
                S.set(r, 3 + i, "no billing", body(italic=True, color=GREY, h="center"))
            else:
                S.set(r, 3 + i, v, body(fmt=fmt, h="right"))
        nums = [v for v in vals if v is not None]
        S.set(r, tot_col, round(sum(nums), 2) if nums else 0, body(fill=GOLD, fmt=fmt, bold=True, h="right"))
    for label, desc, num, den, fmt in (("₹ per shop", "MTD ÷ ECO", "MTD", "ECO", INR),
                                       ("Lines per shop", "TLSD ÷ ECO", "TLSD", "ECO", "0.0")):
        r += 1
        S.heights[r] = 18
        S.set(r, 1, label, body(fill=BAND, italic=True, color=GREY, indent=1))
        S.set(r, 2, desc, body(fill=BAND, italic=True, color=GREY, indent=1))
        for i, c in enumerate(codes):
            v = sm[c][num] / sm[c][den] if sm[c][den] else None
            S.set(r, 3 + i, v, body(fill=BAND, fmt=fmt, italic=True, h="right"))
        tn = sum(sm[c][num] for c in codes)
        td = sum(sm[c][den] for c in codes)
        S.set(r, tot_col, tn / td if td else None, body(fill=GOLD, fmt=fmt, italic=True, bold=True, h="right"))

    # ---------------- by salesman ----------------
    r += 2
    S.heights[r] = 22
    S.merge(r, 1, r, NCOL, "BY SALESMAN (month to date)", sect)
    r += 1
    S.heights[r] = 30
    for i, h in enumerate(["Distributor", "Salesman", f"Today ({rd:%d %b})", "MTD", "Shops (ECO)",
                           "Lines (TLSD)", "DBB1", "DBB2", "Share of MTD"], 1):
        S.set(r, i, h, head_l if i <= 2 else head)
    total_mtd = sum(sm[c]["MTD"] for c in codes)
    for gi, t in enumerate(tabs):
        fill = BAND if gi % 2 else None
        rows = sorted((x for x in t["by_psr"] if x[0] != "Grand Total"), key=lambda x: -x[1])
        for j, (name, mtd, eco, lines) in enumerate(rows):
            r += 1
            S.heights[r] = 18
            ex = t["psr_extra"][name]
            S.set(r, 1, NAMES.get(t["code"], t["partner"]) if j == 0 else None,
                  body(fill=fill, bold=True, color=NAVY, indent=1))
            S.set(r, 2, name.title() if name.isupper() else name, body(fill=fill, indent=1))
            S.set(r, 3, ex["TODSEC"] if ex["TODSEC"] is not None else "-",
                  body(fill=fill, fmt=INR, h="right" if ex["TODSEC"] is not None else "center",
                       color="000000" if ex["TODSEC"] is not None else GREY))
            S.set(r, 4, mtd, body(fill=fill, fmt=INR, h="right"))
            S.set(r, 5, eco, body(fill=fill, fmt="#,##0", h="right"))
            S.set(r, 6, lines, body(fill=fill, fmt="#,##0", h="right"))
            S.set(r, 7, ex["DBB1"], body(fill=fill, fmt="#,##0", h="right"))
            S.set(r, 8, ex["DBB2"], body(fill=fill, fmt="#,##0", h="right"))
            S.set(r, 9, mtd / total_mtd if total_mtd else None, body(fill=fill, fmt="0.0%", h="right"))
    r += 1
    S.heights[r] = 20
    gold_b = dict(fill=GOLD, bold=True)
    S.set(r, 1, f"All {len(codes)} ({B.TOTAL_LABEL})", body(**gold_b, indent=1))
    S.set(r, 2, None, body(**gold_b))
    S.set(r, 3, sum(sm[c]["TODSEC"] or 0 for c in codes), body(**gold_b, fmt=INR, h="right"))
    S.set(r, 4, total_mtd, body(**gold_b, fmt=INR, h="right"))
    S.set(r, 5, sum(sm[c]["ECO"] for c in codes), body(**gold_b, fmt="#,##0", h="right"))
    S.set(r, 6, sum(sm[c]["TLSD"] for c in codes), body(**gold_b, fmt="#,##0", h="right"))
    S.set(r, 7, sum(sm[c]["DBB1"] for c in codes), body(**gold_b, fmt="#,##0", h="right"))
    S.set(r, 8, sum(sm[c]["DBB2"] for c in codes), body(**gold_b, fmt="#,##0", h="right"))
    S.set(r, 9, 1.0 if total_mtd else None, body(**gold_b, fmt="0.0%", h="right"))

    # ---------------- brand / sub-brand and product type ----------------
    def brand_section(rows, heading, g_head, c_head):
        nonlocal r
        if not rows:
            return
        last = 8 + len(codes)
        for c in range(10, last + 1):
            S.widths.setdefault(c, 11)
        tot_val = rows[-1]["mtd_val"] or 1
        r += 2
        S.heights[r] = 22
        S.merge(r, 1, r, max(NCOL, last), heading, sect)
        r += 1
        S.heights[r] = 30
        hdr = [g_head, c_head, "Today pcs", "Today ₹", "MTD pcs", "MTD ₹", "Outlets (distribution)", "Share of MTD ₹"]
        hdr += [f"{c} MTD pcs" for c in codes]
        for i, h in enumerate(hdr, 1):
            S.set(r, i, h, head_l if i <= 2 else head)
        for row in rows:
            r += 1
            S.heights[r] = 18
            lv = row["level"]
            if lv == "total":
                kw = dict(fill=GOLD, bold=True)
                S.set(r, 1, f"All {len(codes)} ({B.TOTAL_LABEL})", body(**kw, indent=1))
                S.set(r, 2, None, body(**kw))
            elif row["depth"] == 0:
                kw = dict(fill=LIGHT, bold=True)
                S.set(r, 1, row["name"], body(**kw, color=NAVY, indent=1))
                S.set(r, 2, None, body(**kw))
            elif row["has_kids"]:
                kw = dict(fill=BAND, bold=True)
                S.set(r, 1, None, body(**kw))
                S.set(r, 2, row["name"], body(**kw, indent=2 * row["depth"] - 1))
            else:
                kw = {}
                S.set(r, 1, None, body())
                S.set(r, 2, row["name"], body(indent=2 * row["depth"]))
            pcs = lambda v: int(v) if float(v).is_integer() else v
            for c, (key, fmt) in enumerate([("today_pcs", "#,##0"), ("today_val", INR), ("mtd_pcs", "#,##0"),
                                            ("mtd_val", INR), ("outlets", "#,##0")], 3):
                v = row[key]
                if key.startswith("today") and not v:
                    S.set(r, c, "-", body(**kw, h="center", color=GREY))
                else:
                    S.set(r, c, pcs(v) if fmt == "#,##0" else v, body(**kw, fmt=fmt, h="right"))
            S.set(r, 8, row["mtd_val"] / tot_val, body(**kw, fmt="0.0%", h="right"))
            for i, code in enumerate(codes):
                v = row["by"].get(code, {}).get("mtd_pcs")
                S.set(r, 9 + i, pcs(v) if v else "-", body(**kw, fmt="#,##0", h="right" if v else "center",
                                                          color="000000" if v else GREY))

    brand_section(brands, "BRAND > SUB-BRAND > PRODUCT (today and month to date; outlets = distribution)",
                  "Brand", "Sub-brand / product")
    brand_section(types, "CATEGORY > PACK SIZE > PRODUCT (Hair Care also by shampoo, conditioner ...; hair colour by pack style)",
                  "Category", "Type / pack size / product")

    # ---------------- day by day ----------------
    r += 2
    S.heights[r] = 22
    S.merge(r, 1, r, NCOL, "DAY BY DAY (sale billed, ₹)", sect)
    r += 1
    S.heights[r] = 20
    for i, h in enumerate(["Date", "Day"] + codes + [B.TOTAL_LABEL], 1):
        S.set(r, i, h, head_l if i <= 2 else head)
    per = {t["code"]: daily(t, rd) for t in tabs}
    days = sorted({d for c in codes for d in per[c]})
    for k, d in enumerate(days):
        r += 1
        S.heights[r] = 18
        fill = BAND if k % 2 else None
        S.set(r, 1, d, body(fill=fill, fmt="dd mmm yyyy", h="left", indent=1))
        S.set(r, 2, f"{d:%A}", body(fill=fill, color=GREY, indent=1))
        for i, c in enumerate(codes):
            v = per[c].get(d)
            S.set(r, 3 + i, round(v, 2) if v else "-",
                  body(fill=fill, fmt=INR, h="right" if v else "center", color="000000" if v else GREY))
        S.set(r, tot_col, round(sum(per[c].get(d, 0) for c in codes), 2),
              body(fill=GOLD, fmt=INR, bold=True, h="right"))
    r += 1
    S.heights[r] = 20
    S.set(r, 1, "Month to date", body(**gold_b, indent=1))
    S.set(r, 2, None, body(**gold_b))
    for i, c in enumerate(codes):
        S.set(r, 3 + i, sm[c]["MTD"], body(**gold_b, fmt=INR, h="right"))
    S.set(r, tot_col, total_mtd, body(**gold_b, fmt=INR, h="right"))

    # ---------------- DBB detail ----------------
    r += 2
    S.heights[r] = 22
    S.merge(r, 1, r, NCOL, "DBB: OUTLET-DAYS THAT COUNT (2+ pcs on one date, GT Retail)", sect)
    r += 1
    S.heights[r] = 20
    hdr = ["Measure", "Outlet", "Distributor", "Salesman", "Date", "Pieces"]
    for i, h in enumerate(hdr, 1):
        S.set(r, i, h, head_l if i <= 4 else head)
    det = [(m, t["code"], p, d, o, q) for t in tabs for (m, p, d, o, q) in t["dbb_detail"]]
    det.sort(key=lambda x: (x[0], codes.index(x[1]), x[2].lower(), x[3], x[4]))
    for k, (m, code, p, d, o, q) in enumerate(det):
        r += 1
        S.heights[r] = 17
        fill = LIGHT if m == "DBB1" else BAND
        S.set(r, 1, f"{m}  {B.DBB[m][0]}", body(fill=fill, bold=True, color=NAVY, indent=1))
        S.set(r, 2, o, body(fill=fill, indent=1))
        S.set(r, 3, code, body(fill=fill, indent=1))
        S.set(r, 4, p.title() if p.isupper() else p, body(fill=fill, indent=1))
        S.set(r, 5, d, body(fill=fill, fmt="dd mmm", h="center"))
        S.set(r, 6, int(q) if float(q).is_integer() else q, body(fill=fill, fmt="#,##0", h="right"))

    # ---------------- notes ----------------
    r += 2
    S.heights[r] = 22
    S.merge(r, 1, r, NCOL, "HOW THESE ARE COUNTED", sect)
    notes = [
        "TODSEC, MTD, ECO, TLSD: General Trade Retail + Wholesale only, the same filter as the distributor "
        f"pivots. GT Selective is left out. {B.TOTAL_LABEL} is the total of all the distributors.",
        "DBB1 / DBB2: an outlet counts once for each date it was billed 2 or more pieces of the product that day, "
        "GT Retail only, as in the DBB1 and DBB2 pivots. 1 pc on one day and 1 pc on another day does not count.",
        f"DBB1 products: {B.DBB['DBB1'][0]}. DBB2 products: {B.DBB['DBB2'][0]}. The product list is set in the "
        "tool's settings for each month.",
        "Made from the four distributor tabs in this file. The numbers on this tab are values, not formulas.",
    ]
    for n in notes:
        r += 1
        S.heights[r] = 30
        S.merge(r, 1, r, NCOL, n, note)
    return S


# ---------------------------------------------------------------- PSR Targets tab
# His layout (WhatsApp image, 10 Dec 2026): per distributor a title with "Total Earning", then
#   PSR Name | TGT RET  SEC.ACH  % Ach  BTD | DBB1 TARGET ACH % BAL | DBB2 TARGET ACH % BAL
#   PSR Name | TLSD TARGET ACH % BAL        | ECO TARGET ACH % BAL  | BILL CUT TGT ACH % BAL
YELLOW, PALE = "FFFF00", "DDEBF7"
IND = '[>=10000000]##\\,##\\,##\\,##0;[>=100000]##\\,##\\,##0;#,##0'
# % cells: arrow + colour by pace (up = on pace for the day of the month, mid = half that pace or more)
PCT_LOOK = {"up": ('"↑ "0%', "C6EFCE", "006100"), "mid": ('"→ "0%', "FFEB9C", "9C5700"),
            "down": ('"↓ "0%', "FFC7CE", "9C0006")}
PSR_HEAD = [
    [("sec", None, ["TGT RET", "SEC.ACH", "% Ach", "BTD"]),
     ("dbb1", "DBB1", ["DBB TARGET", "DBB ACH", "% ACH", "BAL"]),
     ("dbb2", "DBB2", ["DBB TARGET", "DBB ACH", "% ACH", "BAL"])],
    [("tlsd", None, ["TLSD TARGET", "ACH", "% ACH", "BAL"]),
     ("eco", "ECO", ["ECO TARGET", "ECO ACH", "% ACH", "BAL"]),
     ("bill", "BILL CUT", ["BILL CUT TGT", "BILL CUT ACH", "% ACH", "BAL"])],
]


def pct_status(pct, pace):
    if pct is None:
        return None
    return "up" if pct >= pace - 1e-9 else "mid" if pct >= pace / 2 else "down"


def band_text(key, dbb_labels, extras):
    """Yellow band over a block: 'DBB1 - <name> (min 2 pcs) (1500)', 'ECO', 'BILL CUT'."""
    if key in ("DBB1", "DBB2"):
        pay = str(extras.get("pay1" if key == "DBB1" else "pay2") or "").strip()
        return f"{key[:3]} {key[3]} - {dbb_labels.get(key, key)} (min 2 pcs)" + (f" ({pay})" if pay else "")
    if key == "BILL CUT":
        return f"BILL CUT ({B.BILL_MIN}+ bills a day)"
    return key or ""


def psr_layout(blocks, rd, st, dbb_labels, extras, pace):
    S = X.Sheet()
    S.widths[1] = 20
    for i in range(12):
        S.widths[2 + i] = 10 if i % 4 == 2 else 13
    last = 13
    edge = {s: ("thin", "000000") for s in ("left", "right", "top", "bottom")}

    def cell(**k):
        k.setdefault("border", edge)
        k.setdefault("h", "center")
        return st.xf(**k)

    title = st.xf(size=16, bold=True, h="center", border={"top": ("thin", "000000"), "bottom": ("thin", "000000")})
    earn = st.xf(size=14, bold=True, h="right", indent=1, border={"top": ("thin", "000000"), "bottom": ("thin", "000000")})
    band = cell(size=10, bold=True, fill=YELLOW)
    head = cell(size=10, bold=True, fill=PALE, wrap=True)
    note = st.xf(size=9, color=GREY, wrap=True, v="top", indent=1)
    earning = str(extras.get("earning") or "").strip()
    try:
        earning = f"{float(earning):,.0f}" if earning else ""
    except ValueError:
        pass

    r = 1
    S.heights[r] = 28
    S.merge(r, 1, r, last, f"SALESMAN TARGETS  ·  {rd:%d %b %Y}  ·  month to date (1 to {rd.day} {rd:%b})",
            st.xf(size=14, bold=True, color="FFFFFF", fill=NAVY, indent=1))
    r = 2
    S.heights[r] = 30
    S.merge(r, 1, r, last,
            f"% ACH: ↑ green = on pace for day {rd.day} of the month ({pace:.0%} or more), → amber = at least half "
            f"that pace, ↓ red = below. BAL / BTD = what is left (0 once the target is hit). TOTAL = the distributor's "
            f"own month to date. BILL CUT ACH = days this month with {B.BILL_MIN}+ bills (one bill = one outlet billed "
            "by that PSR that day).", note)
    r = 3
    for b in blocks:
        r += 1
        S.heights[r] = 30
        S.merge(r, 1, r, 9, f"{b['title']} -", title)
        S.merge(r, 10, r, last, f"Total Earning - {earning}" if earning else None, earn)
        for half in PSR_HEAD:
            r += 1
            S.heights[r] = 18
            S.merge(r, 1, r + 1, 1, "PSR Name", head)
            c = 2
            for key, band_key, _ in half:
                S.merge(r, c, r, c + 3, band_text(band_key, dbb_labels, extras) if band_key else None, band)
                c += 4
            r += 1
            S.heights[r] = 30
            c = 2
            for _, _, heads in half:
                for h in heads:
                    S.set(r, c, h, head)
                    c += 1
            for row in b["rows"] + ([b["total"]] if b["total"] else []):
                r += 1
                S.heights[r] = 18
                tot = row["total"]
                S.set(r, 1, row["name"], cell(bold=tot, fill=None if tot else PALE))
                c = 2
                for key, _, _ in half:
                    v = row[key]
                    fmt = IND if key == "sec" else "#,##0"
                    S.set(r, c, v["tgt"], cell(fmt=fmt, bold=tot))
                    S.set(r, c + 1, v["ach"], cell(fmt=fmt, bold=tot))
                    look = PCT_LOOK.get(pct_status(v["pct"], pace))
                    if look:
                        S.set(r, c + 2, v["pct"], cell(fmt=look[0], fill=look[1], color=look[2], bold=True))
                    else:
                        S.set(r, c + 2, None, cell())
                    S.set(r, c + 3, v["bal"], cell(fmt=fmt, bold=tot))
                    c += 4
            r += 1
            S.heights[r] = 10
        r += 1
    return S


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx")
    ap.add_argument("--date", help="report date YYYY-MM-DD (default: latest bill date)")
    ap.add_argument("--out", help="output path (default: '<input> - with Summary.xlsx' next to it)")
    a = ap.parse_args()
    rd = dt.date.fromisoformat(a.date) if a.date else None
    tabs, rd = B.build(a.xlsx, rd)
    B.print_summary(tabs, rd)
    out = a.out or os.path.splitext(a.xlsx)[0] + " - with Summary.xlsx"
    with zipfile.ZipFile(a.xlsx) as z:
        st = X.Styles(z.read("xl/styles.xml").decode("utf-8"))
    sheet = layout(tabs, rd, st)
    changed = X.inject(a.xlsx, out, TAB, sheet.xml(tab_color=NAVY), st.patched(), position=0)
    n_src, n_out = X.verify(a.xlsx, out, changed)
    print(f"\nSaved: {out}\n  {n_src} original parts kept, {len(changed)} edited/added: {', '.join(changed)}")


if __name__ == "__main__":
    main()

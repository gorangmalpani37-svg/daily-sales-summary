"""Bridge between the web page (Pyodide, in the user's browser) and the tested report code.

process(src, out, report_date, spec) reads the CombinedSalesData file, works out every number
the daily message and the Summary tab need, writes "<file> + Summary tab" to `out`, and returns
a plain dict (sent to the page as JSON). Runs the same in normal Python, so it is tested here.
"""
import calendar
import datetime as dt
import os
import zipfile
from collections import defaultdict

import sales_core as B
import brands as BR
import summary_tab as ST
import xlsx_tab as X

# What the team message calls DBB 1 / DBB 2. On 8 Dec his message read "DBB 2 :- 40", which is the
# UV 23g count for all 4 distributors, so the message's DBB 2 is UV 23g and DBB 1 is the Elseve
# 80ml shampoos. (His pivot TABS are named the other way round; this is changeable in Settings.)
DEFAULT_SPEC = {
    "DBB1": {"label": "Elseve 80ml shampoo", "auto": "elseve80"},
    "DBB2": {"label": "Garnier UV 23g", "auto": "uv23"},
}
NAMES = ST.NAMES


def _items(tabs, rd):
    """Every product billed GT-Retail this month, with pieces and which DBB it counts for now."""
    start = rd.replace(day=1)
    pcs, info = defaultdict(float), {}
    hit = {k: set() for k in B.DBB}
    for t in tabs:
        for r in t["rows"]:
            if B.norm(r.get("Channel")) not in B.DBB_CHANNELS or not r["_date"] or not (start <= r["_date"] <= rd):
                continue
            lot = B.norm(r.get("Item Lot"))
            if not lot:
                continue
            pcs[lot] += float(r.get("Quantity") or 0)
            # brand / sub-brand / category feed the filters on the Settings page
            info.setdefault(lot, {"item": B.norm(r.get("Item")), "brand": B.norm(r.get("Brand")),
                                  "sub": B.norm(r.get("Sub-Brand")), "cat": B.norm(r.get("Category"))})
            for k, (_label, rule) in B.DBB.items():
                if rule(r):
                    hit[k].add(lot)
    auto = {name: set() for name in B.AUTO_RULES}
    for t in tabs:
        for r in t["rows"]:
            for name, rule in B.AUTO_RULES.items():
                if B.norm(r.get("Item Lot")) in pcs and rule(r):
                    auto[name].add(B.norm(r.get("Item Lot")))
    return [{"lot": lot, **info[lot], "pcs": round(q, 2),
             **{k.lower(): lot in hit[k] for k in B.DBB},
             **{"auto_" + name: lot in auto[name] for name in auto}}
            for lot, q in sorted(pcs.items(), key=lambda kv: kv[0].lower())]


def catalog(src):
    """Product list shipped with the web page (products.json), so the DBB pickers are full before
    any file is processed in a browser. Product names / brand / category only: no sales, no names."""
    tabs = B.read_tabs(src)
    info, auto = {}, {name: set() for name in B.AUTO_RULES}
    for t in tabs:
        for r in t["rows"]:
            lot = B.norm(r.get("Item Lot"))
            if not lot:
                continue
            info.setdefault(lot, {"item": B.norm(r.get("Item")), "brand": B.norm(r.get("Brand")),
                                  "sub": B.norm(r.get("Sub-Brand")), "cat": B.norm(r.get("Category"))})
            for name, rule in B.AUTO_RULES.items():
                if rule(r):
                    auto[name].add(lot)
    return [{"lot": lot, **info[lot], **{"auto_" + n: lot in auto[n] for n in auto}}
            for lot in sorted(info, key=str.lower)]


def file_dates(src):
    """Bill dates in the file (to pick the report date and its month before processing)."""
    tabs = B.read_tabs(src)
    return sorted({r["_date"].isoformat() for t in tabs for r in t["rows"] if r["_date"]})


# salesman target table: (block key in the targets, key in a salesman row, key in the area total)
TARGET_BLOCKS = [("sec", "mtd", "MTD"), ("dbb1", "dbb1", "DBB1"), ("dbb2", "dbb2", "DBB2"),
                 ("tlsd", "tlsd", "TLSD"), ("eco", "eco", "ECO")]
ALL_BLOCKS = [b for b, _, _ in TARGET_BLOCKS] + ["bill"]  # bill = Bill cut (ach typed by hand)


def _target(v):
    """A typed target; empty, 0 or not a number = no target."""
    try:
        f = float(v)
    except (TypeError, ValueError):
        return None
    return f if f > 0 else None


def _block(tgt, a):
    """target / ach / ach% / balance. Secondary is in full rupees here (Gorang 9 Dec: 'ACH in full value
    like the target column'); only the team message uses lakh. ach None = not typed yet (Bill cut):
    shown blank, counted as 0."""
    ach = None if a is None else round(a, 2)
    if tgt is None:
        return {"tgt": None, "ach": ach, "pct": None, "bal": None}
    a = a or 0
    return {"tgt": tgt, "ach": ach, "pct": a / tgt, "bal": round(max(0.0, tgt - a), 2)}


def _typed(v):
    """A typed count (Bill cut ach); empty / not a number = not typed."""
    try:
        return float(v) if v not in (None, "") else None
    except (TypeError, ValueError):
        return None


def target_rows(salesmen, total, targets, codes, total_label, bill_ach=None):
    """The salesman target table: per block target / ach / ach% / balance, then an all-distributors row
    whose target is the sum of the shown salesmen's targets and whose ach is the area total.
    A salesman with a target but no billing in the file yet (e.g. a new PSR such as DEALER) is shown
    under his distributor with ach 0. Names match ignoring capitals and spaces at the ends.
    Bill cut is not in the data file: its target is set like the others, its ach is typed by hand on the
    page (bill_ach, keyed like the targets)."""
    bmap = {}
    for k, v in (bill_ach or {}).items():
        dist, _, name = k.partition("|")
        if _typed(v) is not None:
            bmap[f"{dist.strip()}|{name.strip()}".upper()] = _typed(v)
    tmap = {}
    for k, v in (targets or {}).items():
        dist, _, name = k.partition("|")
        tmap[f"{dist.strip()}|{name.strip()}".upper()] = (dist.strip(), name.strip(), v or {})
    zero = {"mtd": 0, "dbb1": 0, "dbb2": 0, "tlsd": 0, "eco": 0}
    order = list(codes)
    for s in salesmen:
        if s["dist"] not in order:
            order.append(s["dist"])
    rows, sums, used = [], {b: None for b in ALL_BLOCKS}, set()
    bill_sum = None

    def add(dist, name, ach, t):
        nonlocal bill_sum
        row = {"dist": dist, "name": name, "total": False}
        for b, sk, _ in TARGET_BLOCKS:
            tgt = _target(t.get(b))
            row[b] = _block(tgt, ach[sk])
            if tgt is not None:
                sums[b] = (sums[b] or 0) + tgt
        tgt, typed = _target(t.get("bill")), bmap.get(f"{dist}|{name.strip()}".upper())
        row["bill"] = _block(tgt, typed)
        if tgt is not None:
            sums["bill"] = (sums["bill"] or 0) + tgt
        if typed is not None:
            bill_sum = (bill_sum or 0) + typed
        rows.append(row)

    for dist in order:
        for s in sorted((s for s in salesmen if s["dist"] == dist), key=lambda s: -s["mtd"]):
            key = f'{dist}|{s["name"].strip()}'.upper()
            used.add(key)
            add(dist, s["name"], s, tmap.get(key, (None, None, {}))[2])
        extra = [(k, v) for k, v in tmap.items() if k not in used and v[0] == dist
                 and any(_target(x) is not None for x in v[2].values())]
        for k, (d, name, t) in sorted(extra, key=lambda kv: kv[1][1].lower()):
            used.add(k)
            add(d, name, zero, t)
    tot = {"dist": f"All {len(codes)} ({total_label})", "name": "", "total": True}
    for b, _, tk in TARGET_BLOCKS:
        tot[b] = _block(sums[b], total[tk])
    tot["bill"] = _block(sums["bill"], bill_sum)
    return rows + [tot]


def dist_blocks(rows, dists):
    """His per-distributor layout (WhatsApp image, 10 Dec): one block per distributor, salesmen A-Z as in the
    file, and a TOTAL row when the distributor has 2+ rows. TOTAL: target = sum of the salesmen's targets,
    ach = the distributor's own month-to-date figure (Bill cut: sum of what was typed)."""
    out = []
    for d in dists:
        rs = sorted((r for r in rows if not r["total"] and r["dist"] == d["code"]), key=lambda r: r["name"].lower())
        if not rs:
            continue
        tot = None
        if len(rs) > 1:
            tot = {"dist": d["code"], "name": "TOTAL", "total": True}
            for b, _, tk in TARGET_BLOCKS + [("bill", None, None)]:
                tgts = [r[b]["tgt"] for r in rs if r[b]["tgt"] is not None]
                if b == "bill":
                    typed = [r[b]["ach"] for r in rs if r[b]["ach"] is not None]
                    ach = sum(typed) if typed else None
                else:
                    ach = d[tk] or 0
                tot[b] = _block(sum(tgts) if tgts else None, ach)
        out.append({"code": d["code"], "title": d["partner"], "rows": rs, "total": tot})
    return out


def process(src, out=None, report_date=None, spec=None, codes=None, total_label=None, psr_targets=None,
            bill_ach=None, extras=None):
    """extras: {"earning", "pay1", "pay2"} = 'Total Earning' and the DBB payouts shown in the PSR Targets
    headers (typed in Settings). bill_ach: {"DIST|name": typed Bill cut ach}."""
    B.make_dbb(spec or DEFAULT_SPEC)
    if codes is not None or total_label:
        B.set_codes(codes, total_label)
    rd = dt.date.fromisoformat(report_date) if report_date else None
    tabs, rd = B.build(src, rd)
    dates = sorted({r["_date"] for t in tabs for r in t["rows"] if r["_date"]})
    codes = [t["code"] for t in tabs]
    metrics = B.METRICS
    dists = []
    for t in tabs:
        sm = t["summary"]
        dists.append({"code": t["code"], "partner": t["partner"], "name": NAMES.get(t["code"], t["partner"].title()),
                      **{m: sm.get(m) for m in metrics}})
    total = {m: round(sum((d[m] or 0) for d in dists), 2) for m in metrics}
    salesmen = []
    for t in tabs:
        for name, mtd, eco, lines in t["by_psr"]:
            if name == "Grand Total":
                continue
            ex = t["psr_extra"][name]
            salesmen.append({"dist": t["code"], "name": name, "today": ex["TODSEC"] or 0, "mtd": mtd,
                             "eco": eco, "tlsd": lines, "dbb1": ex["DBB1"], "dbb2": ex["DBB2"]})
    daily = []
    per = {t["code"]: ST.daily(t, rd) for t in tabs}
    for d in sorted({d for c in codes for d in per[c]}):
        row = {"date": d.isoformat(), **{c: round(per[c].get(d, 0), 2) for c in codes}}
        row["total"] = round(sum(row[c] for c in codes), 2)
        daily.append(row)
    result = {
        "report_date": rd.isoformat(),
        "month": rd.strftime("%Y-%m"),
        "dates": [d.isoformat() for d in dates if d.strftime("%Y-%m") == rd.strftime("%Y-%m")],
        "codes": codes,
        "dists": dists,
        "total": total,
        "salesmen": salesmen,
        "daily": daily,
        "dbb_labels": {k: B.DBB[k][0] for k in B.DBB},
        "total_label": B.TOTAL_LABEL,
        "dbb_detail": sum(len(t["dbb_detail"]) for t in tabs),
        "items": _items(tabs, rd),
        "targets_table": target_rows(salesmen, total, psr_targets, codes, B.TOTAL_LABEL, bill_ach),
        "pace": rd.day / calendar.monthrange(rd.year, rd.month)[1],
        "brands": BR.brand_table(tabs, rd),
        "types": BR.type_table(tabs, rd),
    }
    result["psr_layout"] = dist_blocks(result["targets_table"], dists)
    result["extras"] = extras or {}
    if out:
        with zipfile.ZipFile(src) as z:
            st = X.Styles(z.read("xl/styles.xml").decode("utf-8"))
            wb = z.read("xl/workbook.xml").decode("utf-8")

        def free(base):  # file already has the tab (an earlier output)
            name, n = base, 1
            while f'name="{name}"' in wb:
                n += 1
                name = f"{base} {n}"
            return name
        name, pname = free(ST.TAB), free(ST.PSR_TAB)
        sheet = ST.layout(tabs, rd, st, brands=result["brands"], types=result["types"])
        psheet = ST.psr_layout(result["psr_layout"], rd, st, result["dbb_labels"], extras or {}, result["pace"])
        styles = st.patched()
        step = out + ".step1"
        changed = set(X.inject(src, step, name, sheet.xml(tab_color=ST.NAVY), styles, position=0))
        try:
            # PSR Targets goes first: it is the table he sends the team
            changed |= set(X.inject(step, out, pname, psheet.xml(tab_color="FFC000"), styles, position=0))
        finally:
            os.remove(step)
        X.verify(src, out, changed)
        result["tab_name"], result["psr_tab_name"] = name, pname
    return result

/* Daily Sales Summary: everything runs in this browser.
   Python (Pyodide) reads the CombinedSalesData file with the same code that was checked against
   the user's own pivots; this file draws the page, builds the team message and keeps the record
   (localStorage). */
"use strict";
const VER = "11";
const PY_FILES = ["sales_core.py", "xlsx_tab.py", "summary_tab.py", "web_api.py", "brands.py"];
const KEY = { settings: "dss.settings", record: "dss.record", items: "dss.items", general: "dss.general", bill: "dss.billcut" };
const DEFAULT_DBB = {
  DBB1: { label: "Elseve 80ml shampoo", auto: "elseve80" },
  DBB2: { label: "Garnier UV 23g", auto: "uv23" },
};
const AUTO_TEXT = {
  elseve80: "Elseve shampoo in the 75-85 ml pack, whatever the item is called",
  uv23: "Garnier Bright Complete UV 23g",
};
const METRIC_TEXT = {
  TODSEC: "Sale billed on the report date", MTD: "Sale billed this month", ECO: "Shops billed this month",
  TLSD: "Lines billed this month", DBB1: "", DBB2: "",
};
const TARGET_KEY = { MTD: "sec", ECO: "eco", TLSD: "tlsd", DBB1: "dbb1", DBB2: "dbb2" };

const $ = (id) => document.getElementById(id);
const S = { py: null, ready: null, bytes: null, fileName: "", outBytes: null, res: null, pending: null, catalog: [] };

// ---------------------------------------------------------------- storage
const load = (k, d) => { try { return JSON.parse(localStorage.getItem(k)) ?? d; } catch { return d; } };
const save = (k, v) => localStorage.setItem(k, JSON.stringify(v));
const allSettings = () => load(KEY.settings, {});
const record = () => load(KEY.record, {});
// distributor short codes + the total column's name: same for every month
const general = () => ({ codes: {}, total_label: "Total", ...load(KEY.general, {}) });

function settingsFor(month) {
  const all = allSettings();
  if (all[month]) return fill(all[month]);
  // new month: carry over the message lines and DBB products, never the targets
  const prev = Object.keys(all).filter((m) => m < month).sort().pop();
  const base = prev ? all[prev] : {};
  return fill({ greeting: base.greeting, hq: base.hq, dbb: base.dbb, spark: base.spark, layout: base.layout, targets: {}, _new: true });
}
function fill(s) {
  return {
    greeting: s.greeting ?? "Good evening everyone",
    hq: s.hq ?? "",
    targets: s.targets ?? {},
    dbb: s.dbb ?? JSON.parse(JSON.stringify(DEFAULT_DBB)),
    spark: s.spark ?? "",
    psr_targets: s.psr_targets ?? {},
    layout: s.layout ?? {},   // PSR Targets headers: { earning, pay1, pay2 }
    _new: !!s._new,
  };
}
function storeSettings(month, s) {
  const all = allSettings();
  const { _new, ...clean } = s;
  all[month] = clean;
  save(KEY.settings, all);
}

// Bill cut ach is not in the data file: typed on the Today page, kept per report date. It is a month-to-date
// count, so a new date starts from the latest earlier date of the same month.
function billFor(date) {
  const all = load(KEY.bill, {});
  if (all[date]) return all[date];
  const prev = Object.keys(all).filter((d) => d < date && d.slice(0, 7) === date.slice(0, 7)).sort().pop();
  return prev ? { ...all[prev] } : {};
}
function setBill(date, key, value) {
  const all = load(KEY.bill, {}), cur = billFor(date);
  if (value === "" || value == null) delete cur[key]; else cur[key] = value;
  all[date] = cur;
  save(KEY.bill, all);
}

// ---------------------------------------------------------------- formatting
const inr = (x) => "₹" + Math.round(x || 0).toLocaleString("en-IN");
const int = (x) => (x == null || x === "" ? "" : Number(x).toLocaleString("en-IN"));
const trunc = (x, d) => { const p = 10 ** d; return (Math.floor(x * p + 1e-6) / p).toFixed(d); };
const lakh = (x) => (x || 0) / 1e5;
const num = (x) => (x === "" || x == null ? null : Number(x));
const monthName = (m) => new Date(m + "-01T00:00:00").toLocaleDateString("en-IN", { month: "long", year: "numeric" });
const dayLabel = (d) => new Date(d + "T00:00:00").toLocaleDateString("en-GB", { weekday: "short", day: "2-digit", month: "short" });
const daysInMonth = (d) => { const x = new Date(d + "T00:00:00"); return new Date(x.getFullYear(), x.getMonth() + 1, 0).getDate(); };
const esc = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));

function buildMessage(total, st, spark) {
  const tg = st.targets || {};
  const of = (k) => (num(tg[k]) ? "/" + Number(tg[k]) : "");
  const lines = [st.greeting || "Good evening everyone"];
  if (st.hq) lines.push(st.hq);
  lines.push("");
  lines.push(`Today's Secondary :- ${trunc(lakh(total.TODSEC), 2)}`);
  lines.push(`MTD Secondary :- ${trunc(lakh(total.MTD), 1)}${of("sec")}`);
  lines.push(`MTD TLSD :- ${total.TLSD}${of("tlsd")}`);
  lines.push(`MTD ECO :- ${total.ECO}${of("eco")}`);
  lines.push(`MTD DBB 1 :- ${total.DBB1}${of("dbb1")}`);
  lines.push(`MTD DBB 2 :- ${total.DBB2}${of("dbb2")}`);
  if (spark !== "" && spark != null) lines.push(`Spark PSR count :- ${spark}`);
  return lines.join("\n");
}

// ---------------------------------------------------------------- python
async function initPy() {
  setStatus("Getting ready… (first time takes about 15 seconds)");
  const py = await loadPyodide();
  await py.loadPackage("micropip");
  await py.runPythonAsync("import micropip\nawait micropip.install('openpyxl')");
  for (const f of PY_FILES) {
    const txt = await (await fetch(`py/${f}?v=${VER}`)).text();
    py.FS.writeFile(`/home/pyodide/${f}`, txt);
  }
  py.runPython("import sys, json\nsys.path.insert(0, '/home/pyodide')\nimport web_api");
  S.py = py;
  setStatus("Ready", "ready");
  return py;
}
function pyCall(code, args) {
  S.py.globals.set("ARGS", JSON.stringify(args || {}));
  try {
    return JSON.parse(S.py.runPython(code));
  } catch (e) {
    const msg = String(e.message || e);
    const last = msg.trim().split("\n").filter(Boolean).pop() || msg;
    throw new Error(last.replace(/^SystemExit: /, ""));
  }
}

// ---------------------------------------------------------------- processing
async function takeFile(file) {
  if (!file) return;
  if (!/\.xlsx$/i.test(file.name)) return showError("Please choose the .xlsx file downloaded from the system.");
  S.bytes = new Uint8Array(await file.arrayBuffer());
  S.fileName = file.name;
  hideError();
  $("drop").classList.add("busy");
  $("drop").querySelector(".drop-main").innerHTML = `Reading <b>${esc(file.name)}</b>…`;
  try {
    await S.ready;
    S.py.FS.writeFile("/home/pyodide/in.xlsx", S.bytes);
    const dates = pyCall("json.dumps(web_api.file_dates('/home/pyodide/in.xlsx'))");
    if (!dates.length) throw new Error("No bill dates found in this file.");
    fillDates(dates, dates[dates.length - 1]);
    run(dates[dates.length - 1]);
  } catch (e) {
    showError("Could not read this file: " + e.message);
  } finally {
    $("drop").classList.remove("busy");
    $("drop").querySelector(".drop-main").innerHTML = "Drop today's <b>CombinedSalesData</b> file here";
  }
}

function fillDates(dates, chosen) {
  const month = chosen.slice(0, 7);
  $("reportDate").innerHTML = dates.filter((d) => d.slice(0, 7) === month).reverse()
    .map((d) => `<option value="${d}" ${d === chosen ? "selected" : ""}>${dayLabel(d)} ${d.slice(0, 4)}</option>`).join("");
}

function run(reportDate) {
  const month = reportDate.slice(0, 7);
  const st = settingsFor(month);
  if (st._new && !allSettings()[month]) storeSettings(month, st); // keep the carried-over products for the month
  const g = general();
  const res = pyCall(
    "a = json.loads(ARGS)\njson.dumps(web_api.process('/home/pyodide/in.xlsx', '/home/pyodide/out.xlsx', a['rd'], a['spec'], a['codes'], a['total'], a['psr'], a['bill'], a['extras']))",
    { rd: reportDate, spec: st.dbb, codes: g.codes, total: g.total_label, psr: st.psr_targets,
      bill: billFor(reportDate), extras: st.layout });
  S.res = res;
  S.outBytes = S.py.FS.readFile("/home/pyodide/out.xlsx");
  save(KEY.items, { month: res.month, file: S.fileName, items: res.items,
    dists: res.dists.map((d) => ({ partner: d.partner, code: d.code, name: d.name })),
    psr: res.targets_table.filter((r) => !r.total).map((r) => ({ dist: r.dist, name: r.name })) });
  const g0 = general(), known = g0.salesmen || [];
  for (const r of res.salesmen) if (!known.some((k) => k.dist === r.dist && k.name.trim() === r.name.trim())) known.push({ dist: r.dist, name: r.name });
  save(KEY.general, { ...g0, salesmen: known });
  $("result").classList.remove("hidden");
  $("fileName").textContent = S.fileName;
  $("spark").value = st.spark;
  renderToday();
  saveSnapshot();
  if (editing && !$("view-settings").classList.contains("hidden")) renderSettingsKeep(editing.month);
}

function saveSnapshot() {
  const res = S.res; if (!res) return;
  const st = settingsFor(res.month);
  const spark = $("spark").value;
  const rec = record();
  rec[res.report_date] = {
    date: res.report_date, saved_at: new Date().toISOString(), file: S.fileName,
    total: res.total, dists: res.dists.map(({ code, name, ...m }) => ({ code, ...m })),
    targets: st.targets, spark, dbb_labels: res.dbb_labels,
    salesmen: res.salesmen, targets_table: res.targets_table, psr_targets: st.psr_targets,
    brands: noBy(res.brands), types: noBy(res.types),
    message: buildMessage(res.total, st, spark),
  };
  save(KEY.record, rec);
  $("savedBadge").textContent = `✓ Saved to record (${dayLabel(res.report_date)})`;
}

// ---------------------------------------------------------------- today view
function renderToday() {
  const res = S.res, st = settingsFor(res.month);
  $("hqLabel").textContent = st.hq;
  const msg = buildMessage(res.total, st, $("spark").value);
  $("message").textContent = msg;
  $("waBtn").href = "https://wa.me/?text=" + encodeURIComponent(msg);
  const noTargets = !Object.values(st.targets || {}).some((v) => num(v));
  $("targetsNote").classList.toggle("hidden", !noTargets);
  $("targetsNote").innerHTML = `Targets for <b>${monthName(res.month)}</b> are not set yet, so the message shows the numbers without targets. <a href="#" id="goSettings">Set them in Settings</a>.`;
  $("goSettings").onclick = (e) => { e.preventDefault(); show("settings"); };
  $("pace").innerHTML = paceHtml(res.total, st.targets, res.report_date);
  renderSummary(res, st);
  renderSalesmen(res);
  renderTargets(res, st);
  renderBrands(res);
  renderDays(res);
}

function paceHtml(total, targets, rd) {
  const dim = daysInMonth(rd), day = Number(rd.slice(8, 10)), pace = day / dim, left = dim - day;
  const rows = [
    ["Secondary", total.MTD / 1e5, num(targets.sec), (v) => trunc(v, 1) + " L"],
    ["TLSD", total.TLSD, num(targets.tlsd), int],
    ["ECO", total.ECO, num(targets.eco), int],
    ["DBB 1", total.DBB1, num(targets.dbb1), int],
    ["DBB 2", total.DBB2, num(targets.dbb2), int],
  ];
  let h = "";
  for (const [name, v, t, f] of rows) {
    if (!t) {
      h += `<div class="pace-row"><div class="pace-name">${name}</div><div class="muted small">no target set</div><div class="pace-num"><b>${f(v)}</b></div></div>`;
      continue;
    }
    const p = v / t, cls = p >= pace ? "ahead" : "behind";
    h += `<div class="pace-row"><div class="pace-name">${name}</div>
      <div class="pace-bar"><div class="pace-fill ${cls}" style="width:${Math.min(100, p * 100).toFixed(1)}%"></div>
      <div class="pace-mark" style="left:${(pace * 100).toFixed(1)}%" title="Where an even pace would be today"></div></div>
      <div class="pace-num"><b>${f(v)}</b> / ${f(t)} · ${(p * 100).toFixed(0)}%</div></div>`;
  }
  const sec = num(targets.sec);
  const need = sec && left > 0 ? Math.max(0, sec * 1e5 - total.MTD) / left : null;
  h += `<div class="pace-foot muted small">Day ${day} of ${dim}. The line on each bar is where an even pace would be today.` +
    (need != null ? ` To reach ${sec} L, about <b>${trunc(need / 1e5, 2)} L a day</b> is needed for the ${left} days left.` : "") + "</div>";
  return h;
}

function renderSummary(res, st) {
  const codes = res.codes, tg = st.targets || {};
  const labels = { ...METRIC_TEXT, DBB1: `Outlet-days with 2+ pcs of ${res.dbb_labels.DBB1}`, DBB2: `Outlet-days with 2+ pcs of ${res.dbb_labels.DBB2}` };
  const names = { DBB1: "DBB 1", DBB2: "DBB 2" };
  let h = `<tr><th>Code</th><th style="text-align:left">What it means</th>${codes.map((c) => `<th>${c}</th>`).join("")}<th class="total">${esc(res.total_label)}</th><th>Target</th><th>Done</th></tr>`;
  for (const m of ["TODSEC", "MTD", "ECO", "TLSD", "DBB1", "DBB2"]) {
    const money = m === "TODSEC" || m === "MTD";
    const cell = (v) => (v == null ? `<td class="nil">no billing</td>` : `<td>${money ? inr(v) : int(v)}</td>`);
    let t = TARGET_KEY[m] ? num(tg[TARGET_KEY[m]]) : null;
    if (m === "MTD" && t) t = t * 1e5;
    const done = t ? ((res.total[m] / t) * 100).toFixed(0) + "%" : "";
    h += `<tr><td class="code">${names[m] || m}</td><td class="desc">${esc(labels[m])}</td>${res.dists.map((d) => cell(d[m])).join("")}` +
      `<td class="total">${money ? inr(res.total[m]) : int(res.total[m])}</td><td>${t ? (money ? inr(t) : int(t)) : ""}</td><td>${done}</td></tr>`;
  }
  $("summaryTable").innerHTML = h;
}

function renderSalesmen(res) {
  const totMtd = res.total.MTD || 1;
  const nameOf = Object.fromEntries(res.dists.map((d) => [d.code, d.name]));
  let h = `<tr><th>Distributor</th><th style="text-align:left">Salesman</th><th>Today</th><th>MTD</th><th>Shops (ECO)</th><th>Lines (TLSD)</th><th>DBB 1</th><th>DBB 2</th><th>Share</th></tr>`;
  for (const code of res.codes) {
    const rows = res.salesmen.filter((s) => s.dist === code).sort((a, b) => b.mtd - a.mtd);
    rows.forEach((s, i) => {
      h += `<tr><td class="dist">${i === 0 ? esc(nameOf[code]) : ""}</td><td class="left">${esc(s.name)}</td>` +
        `<td>${s.today ? inr(s.today) : '<span class="nil">-</span>'}</td><td>${inr(s.mtd)}</td><td>${s.eco}</td><td>${s.tlsd}</td>` +
        `<td>${s.dbb1}</td><td>${s.dbb2}</td><td>${((s.mtd / totMtd) * 100).toFixed(1)}%</td></tr>`;
    });
  }
  const t = res.total;
  h += `<tr class="totrow"><td>All ${res.codes.length} (${esc(res.total_label)})</td><td></td><td>${inr(t.TODSEC)}</td><td>${inr(t.MTD)}</td><td>${t.ECO}</td><td>${t.TLSD}</td><td>${t.DBB1}</td><td>${t.DBB2}</td><td>100%</td></tr>`;
  $("salesTable").innerHTML = h;
}

// His PSR target layout (WhatsApp image, 10 Dec): per distributor, Secondary + DBB 1 + DBB 2 on top,
// TLSD + ECO + Bill cut below. Worked out in Python (web_api.dist_blocks); the Excel tab is the same.
const LAY = [
  [["sec", null, ["TGT RET", "SEC.ACH", "% Ach", "BTD"]], ["dbb1", "DBB1", ["DBB TARGET", "DBB ACH", "% ACH", "BAL"]],
   ["dbb2", "DBB2", ["DBB TARGET", "DBB ACH", "% ACH", "BAL"]]],
  [["tlsd", null, ["TLSD TARGET", "ACH", "% ACH", "BAL"]], ["eco", "ECO", ["ECO TARGET", "ECO ACH", "% ACH", "BAL"]],
   ["bill", "BILL CUT", ["BILL CUT TGT", "BILL CUT ACH", "% ACH", "BAL"]]],
];
const ARROW = { up: "↑", mid: "→", down: "↓" };
const pctStatus = (pct, pace) => (pct == null ? null : pct >= pace - 1e-9 ? "up" : pct >= pace / 2 ? "mid" : "down");
function bandText(k, res, st) {
  if (k === "DBB1" || k === "DBB2") {
    const pay = String((st.layout || {})[k === "DBB1" ? "pay1" : "pay2"] ?? "").trim();
    return `DBB ${k[3]} - ${res.dbb_labels[k]} (min 2 pcs)` + (pay ? ` (${pay})` : "");
  }
  return k || "";
}
const blk = (tgt, a) => (tgt == null ? { tgt: null, ach: a, pct: null, bal: null }
  : { tgt, ach: a, pct: (a || 0) / tgt, bal: Math.max(0, tgt - (a || 0)) });
// Bill cut ach comes from what is typed now (so the page updates before the Excel is rebuilt)
function withBill(b, bills) {
  const typed = (r) => { const v = num(bills[`${r.dist}|${r.name.trim()}`]); return v == null || isNaN(v) ? null : v; };
  const rows = b.rows.map((r) => ({ ...r, bill: blk(r.bill.tgt, typed(r)) }));
  let total = b.total;
  if (total) {
    const tg = rows.map((r) => r.bill.tgt).filter((x) => x != null), ty = rows.map((r) => r.bill.ach).filter((x) => x != null);
    total = { ...total, bill: blk(tg.length ? tg.reduce((x, y) => x + y, 0) : null, ty.length ? ty.reduce((x, y) => x + y, 0) : null) };
  }
  return { ...b, rows, total };
}
function renderTargets(res, st) {
  const any = Object.values(st.psr_targets || {}).some((t) => Object.values(t || {}).some((v) => num(v)));
  $("targetsNoneNote").classList.toggle("hidden", any);
  $("goPsr").onclick = (e) => { e.preventDefault(); show("settings"); };
  const bills = billFor(res.report_date), lay = st.layout || {};
  const earn = String(lay.earning ?? "").trim();
  const earnTxt = earn ? (isNaN(Number(earn)) ? earn : Number(earn).toLocaleString("en-IN")) : "";
  const f = (k, x) => (x == null ? "" : k === "sec" ? Math.round(x).toLocaleString("en-IN") : int(Math.round(x * 100) / 100));
  let h = "";
  for (const b0 of res.psr_layout || []) {
    const b = withBill(b0, bills);
    h += `<div class="psrBlock"><div class="psrTitle"><span class="nm">${esc(b.title)} -</span>` +
      `<span class="earn">${earnTxt ? "Total Earning - " + esc(earnTxt) : ""}</span></div>`;
    for (const half of LAY) {
      h += `<table class="lay"><tr><th class="hd" rowspan="2">PSR Name</th>` +
        half.map(([, k]) => `<th class="band" colspan="4">${esc(bandText(k, res, st))}</th>`).join("") + `</tr><tr>` +
        half.map(([, , hs]) => hs.map((x) => `<th class="hd">${x}</th>`).join("")).join("") + `</tr>`;
      for (const row of b.rows.concat(b.total ? [b.total] : [])) {
        h += `<tr class="${row.total ? "tot" : ""}"><td class="${row.total ? "" : "nm"}">${esc(row.name)}</td>`;
        for (const [k] of half) {
          const v = row[k], stt = pctStatus(v.pct, res.pace);
          const ach = k === "bill" && !row.total
            ? `<input type="number" min="0" step="1" class="billIn" data-key="${esc(row.dist + "|" + row.name.trim())}" value="${esc(bills[row.dist + "|" + row.name.trim()] ?? "")}" title="Typed by hand: bill cut so far this month">`
            : f(k, v.ach);
          h += `<td>${f(k, v.tgt)}</td><td>${ach}</td>` +
            `<td class="pct ${stt || ""}">${stt ? `${ARROW[stt]} ${Math.round(v.pct * 100)}%` : ""}</td><td>${f(k, v.bal)}</td>`;
        }
        h += `</tr>`;
      }
      h += `</table>`;
    }
    h += `</div>`;
  }
  $("psrLayout").innerHTML = h;
  document.querySelectorAll(".billIn").forEach((i) => (i.onchange = () => {
    setBill(res.report_date, i.dataset.key, i.value.trim());
    // re-run so the totals, the saved day and the Excel all carry the new figure; keep the cursor where it went
    setTimeout(() => {
      const next = document.activeElement && document.activeElement.classList.contains("billIn") ? document.activeElement.dataset.key : null;
      try { run(res.report_date); } catch (e) { showError(e.message); }
      if (next) { const el = [...document.querySelectorAll(".billIn")].find((x) => x.dataset.key === next); if (el) el.focus(); }
    }, 0);
  }));
}

// ---------------------------------------------------------------- brands
// rows come as a tree (path = [brand, sub-brand, product] or [category, (type), pack, product]).
// Saved days keep everything above the product level, without the per-distributor split.
const noBy = (rows) => (rows || []).filter((r) => !r.leaf).map(({ by, ...r }) => r);
const BRAND_KEYS = ["today_pcs", "today_val", "mtd_pcs", "mtd_val", "outlets"];
const toggled = new Set();   // nodes the user opened or closed by hand
let allProducts = false;     // "Show every product"
const keyOf = (r) => r.path.join("|");
function isOpen(r) {           // a node holding products starts closed, the rest open
  const def = !(r.has_kids && !r.leaf && r.kidsAreLeaves) || allProducts;
  return toggled.has(keyOf(r)) ? !def : def;
}
function brandRows(rows, code) {
  const kidsLeaf = new Set(rows.filter((r) => r.leaf).map((r) => r.path.slice(0, -1).join("|")));
  rows = rows.map((r) => ({ ...r, kidsAreLeaves: kidsLeaf.has(keyOf(r)) }));
  if (!code) return rows;
  return rows.map((r) => ({ ...r, ...(r.by[code] || Object.fromEntries(BRAND_KEYS.map((k) => [k, 0]))) }))
    .filter((r) => r.level === "total" || r.mtd_pcs || r.mtd_val);
}
function brandTableHtml(rows, gHead, cHead, total_label, n) {
  const tot = rows.find((r) => r.level === "total") || {};
  const share = (v) => (tot.mtd_val ? `${((v / tot.mtd_val) * 100).toFixed(1)}%` : "");
  const pcs = (v) => (v ? int(v) : '<span class="nil">-</span>');
  const val = (v) => (v ? inr(v) : '<span class="nil">-</span>');
  const open = {};
  for (const r of rows) if (r.level !== "total") open[keyOf(r)] = isOpen(r);
  const shown = (r) => r.path.slice(0, -1).every((_, i) => open[r.path.slice(0, i + 1).join("|")] !== false);
  let h = `<tr><th>${gHead}</th><th style="text-align:left">${cHead}</th><th>Today pcs</th><th>Today ₹</th><th>MTD pcs</th><th>MTD ₹</th><th>Outlets</th><th>Share</th></tr>`;
  for (const r of rows) {
    const cells = `<td>${pcs(r.today_pcs)}</td><td>${val(r.today_val)}</td><td>${int(r.mtd_pcs)}</td><td>${inr(r.mtd_val)}</td><td>${int(r.outlets)}</td><td>${share(r.mtd_val)}</td>`;
    if (r.level === "total") { h += `<tr class="totrow"><td>All ${n} (${esc(total_label)})</td><td></td>${cells}</tr>`; continue; }
    const arrow = r.has_kids ? `<span class="arrow ${open[keyOf(r)] ? "" : "shut"}"></span>` : "";
    const cls = ["d" + r.depth, r.has_kids ? "fold" : "", r.leaf ? "leaf" : "", r.depth === 0 ? "bgroup" : "", shown(r) ? "" : "hidden"].join(" ");
    const name = r.depth === 0 ? `<td>${arrow}${esc(r.name)}</td><td></td>`
      : `<td></td><td class="left" style="padding-left:${10 + 18 * (r.depth - 1)}px">${arrow}${esc(r.name)}</td>`;
    h += `<tr class="${cls}" data-key="${esc(keyOf(r))}">${name}${cells}</tr>`;
  }
  return h;
}
function renderBrands(res) {
  const sel = $("brandDist"), cur = sel.value;
  sel.innerHTML = `<option value="">All distributors</option>` +
    res.dists.map((d) => `<option value="${d.code}" ${d.code === cur ? "selected" : ""}>${esc(d.name)}</option>`).join("");
  const code = sel.value, n = code ? 1 : res.codes.length;
  const label = code ? (res.dists.find((d) => d.code === code) || {}).name || code : res.total_label;
  $("brandTable").innerHTML = brandTableHtml(brandRows(res.brands || [], code), "Brand", "Sub-brand / product", label, n);
  $("typeTable").innerHTML = brandTableHtml(brandRows(res.types || [], code), "Category", "Type / pack size / product", label, n);
  $("allProducts").textContent = allProducts ? "Hide products" : "Show every product";
  document.querySelectorAll("#brandTable tr.fold, #typeTable tr.fold").forEach((tr) => tr.onclick = () => {
    const k = tr.dataset.key;
    toggled.has(k) ? toggled.delete(k) : toggled.add(k);
    renderBrands(S.res);
  });
}

function exportBrandsCsv() {
  const rec = record();
  const days = Object.values(rec).filter((r) => r.brands).sort((a, b) => (a.date < b.date ? -1 : 1));
  const lines = [["Date", "Table", "Path", "Name", "Today pcs", "Today value", "MTD pcs", "MTD value", "Outlets"]];
  for (const d of days) {
    for (const [tbl, rows] of [["Brand", d.brands], ["Product type", d.types || []]]) {
      for (const r of rows) lines.push([d.date, tbl, (r.path || [r.group]).join(" > "), r.name,
        r.today_pcs, r.today_val, r.mtd_pcs, r.mtd_val, r.outlets]);
    }
  }
  const csv = lines.map((l) => l.map((v) => { const s = v == null ? "" : String(v); return /[",\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s; }).join(",")).join("\r\n");
  download(new Blob(["﻿" + csv], { type: "text/csv" }), `Brand record ${new Date().toISOString().slice(0, 10)}.csv`);
}

function renderDays(res) {
  const max = Math.max(...res.daily.map((d) => d.total), 1);
  $("dayBars").innerHTML = res.daily.map((d) =>
    `<div class="daybar ${d.date === res.report_date ? "today" : ""}"><div>${dayLabel(d.date)}</div>` +
    `<div class="b"><span style="width:${((d.total / max) * 100).toFixed(1)}%"></span></div><div class="v">${inr(d.total)}</div></div>`).join("") +
    `<div class="daybar"><div><b>Month</b></div><div></div><div class="v"><b>${inr(res.total.MTD)}</b></div></div>`;
}

// ---------------------------------------------------------------- month view
function renderMonth() {
  const rec = record();
  const months = [...new Set([...Object.keys(rec).map((d) => d.slice(0, 7)), ...(S.res ? [S.res.month] : [])])].sort().reverse();
  const sel = $("monthSel");
  const cur = sel.value && months.includes(sel.value) ? sel.value : months[0];
  sel.innerHTML = months.map((m) => `<option value="${m}" ${m === cur ? "selected" : ""}>${monthName(m)}</option>`).join("");
  if (!cur) {
    $("monthPace").innerHTML = `<div class="muted">Nothing saved yet. Process a file on the Today page.</div>`;
    $("recordTable").innerHTML = "";
    return;
  }
  const days = Object.values(rec).filter((r) => r.date.slice(0, 7) === cur).sort((a, b) => (a.date < b.date ? 1 : -1));
  const st = settingsFor(cur);
  $("monthPace").innerHTML = days.length ? `<div class="muted small" style="margin-bottom:6px">As of ${dayLabel(days[0].date)}</div>` + paceHtml(days[0].total, st.targets, days[0].date)
    : `<div class="muted">No days saved for this month.</div>`;
  let h = `<tr><th>Date</th><th>Today's sale</th><th>MTD</th><th>TLSD</th><th>ECO</th><th>DBB 1</th><th>DBB 2</th><th>Spark PSR</th><th></th></tr>`;
  for (const r of days) {
    h += `<tr><td>${dayLabel(r.date)}</td><td>${inr(r.total.TODSEC)}</td><td>${inr(r.total.MTD)}</td><td>${r.total.TLSD}</td>` +
      `<td>${r.total.ECO}</td><td>${r.total.DBB1}</td><td>${r.total.DBB2}</td><td>${esc(r.spark)}</td>` +
      `<td><button class="copyOld" data-d="${r.date}">Copy message</button></td></tr>`;
  }
  $("recordTable").innerHTML = h;
  document.querySelectorAll(".copyOld").forEach((b) => b.onclick = () => copyText(rec[b.dataset.d].message, b));
}

function exportRecord() {
  const rec = record();
  const rows = Object.values(rec).sort((a, b) => (a.date < b.date ? -1 : 1));
  const codes = [...new Set(rows.flatMap((r) => r.dists.map((d) => d.code)))];
  const head = ["Date", "Today's sale", "MTD sale", "TLSD", "ECO", "DBB 1", "DBB 2", "Spark PSR count",
    "Target secondary (L)", "Target TLSD", "Target ECO", "Target DBB 1", "Target DBB 2",
    ...codes.flatMap((c) => [`${c} today`, `${c} MTD`, `${c} ECO`, `${c} TLSD`, `${c} DBB 1`, `${c} DBB 2`]), "File"];
  const lines = [head];
  for (const r of rows) {
    const t = r.total, g = r.targets || {}, by = Object.fromEntries(r.dists.map((d) => [d.code, d]));
    lines.push([r.date, t.TODSEC, t.MTD, t.TLSD, t.ECO, t.DBB1, t.DBB2, r.spark, g.sec, g.tlsd, g.eco, g.dbb1, g.dbb2,
      ...codes.flatMap((c) => { const d = by[c] || {}; return [d.TODSEC, d.MTD, d.ECO, d.TLSD, d.DBB1, d.DBB2]; }), r.file]);
  }
  const csv = lines.map((l) => l.map((v) => { const s = v == null ? "" : String(v); return /[",\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s; }).join(",")).join("\r\n");
  download(new Blob(["﻿" + csv], { type: "text/csv" }), `Sales record ${new Date().toISOString().slice(0, 10)}.csv`);
}

// ---------------------------------------------------------------- settings view
let editing = null; // {month, s}
function renderSettings() {
  const months = new Set([...Object.keys(allSettings()), ...Object.keys(record()).map((d) => d.slice(0, 7))]);
  const thisMonth = S.res ? S.res.month : new Date().toISOString().slice(0, 7);
  months.add(thisMonth);
  const sel = $("setMonth");
  const cur = editing?.month || thisMonth;
  sel.innerHTML = [...months].sort().reverse().map((m) => `<option value="${m}" ${m === cur ? "selected" : ""}>${monthName(m)}</option>`).join("");
  editing = { month: cur, s: settingsFor(cur) };
  const s = editing.s;
  $("s_greeting").value = s.greeting; $("s_hq").value = s.hq;
  $("t_sec").value = s.targets.sec ?? ""; $("t_tlsd").value = s.targets.tlsd ?? ""; $("t_eco").value = s.targets.eco ?? "";
  $("t_dbb1").value = s.targets.dbb1 ?? ""; $("t_dbb2").value = s.targets.dbb2 ?? "";
  $("l_earn").value = s.layout.earning ?? ""; $("l_pay1").value = s.layout.pay1 ?? ""; $("l_pay2").value = s.layout.pay2 ?? "";
  $("settingsSaved").textContent = s._new ? `Not saved yet for ${monthName(cur)}: products carried over from the month before, targets empty.` : "";
  document.querySelectorAll(".card.dbb").forEach((card) => renderDbb(card));
  psrEdit = JSON.parse(JSON.stringify(s.psr_targets || {}));
  renderPsr();
  const g = general();
  const dists = (load(KEY.items, {}).dists) || Object.entries(g.codes).map(([partner, code]) => ({ partner, code }));
  $("s_total").value = g.total_label;
  $("distList").innerHTML = dists.length
    ? dists.map((d) => `<label class="field">${esc(titleCase(d.partner))}<input type="text" class="distCode" data-partner="${esc(d.partner)}" value="${esc(g.codes[d.partner.toUpperCase()] || d.code)}"></label>`).join("")
    : `<div class="muted small">Process a file first to see its distributors here.</div>`;
}
const titleCase = (s) => String(s || "").toLowerCase().replace(/\b\w/g, (c) => c.toUpperCase());

// DBB product pickers: filters (brand / sub-brand / category / search / ticked only) + tick all shown
function dbbState(card) {
  const key = card.dataset.key, spec = editing.s.dbb[key];
  // built-in product list + whatever the last processed file had (the file wins: it has pieces)
  const byLot = new Map(S.catalog.map((it) => [it.lot, { ...it }]));
  for (const it of (load(KEY.items, {}).items) || []) byLot.set(it.lot, { ...(byLot.get(it.lot) || {}), ...it });
  const items = [...byLot.values()];
  const chosen = new Set(spec.items || []);
  const isOn = (it) => (spec.items ? chosen.has(it.lot) : !!it["auto_" + spec.auto]);
  return { key, spec, items, isOn };
}
const uniq = (xs) => [...new Set(xs.filter(Boolean))].sort((a, b) => a.localeCompare(b));
function fillSelect(sel, allText, values) {
  const cur = sel.value;
  sel.innerHTML = `<option value="">${allText}</option>` + values.map((v) => `<option value="${esc(v)}">${esc(v)}</option>`).join("");
  sel.value = values.includes(cur) ? cur : "";
}

function renderDbb(card) {
  const { key, spec, items } = dbbState(card);
  card.querySelector(".dbbLabel").value = spec.label;
  card.querySelector(".dbbMode").innerHTML = spec.items
    ? `Counting the <b>${spec.items.length}</b> ticked products. <a href="#" class="toAuto">Use the automatic rule instead</a>`
    : `Automatic: ${esc(AUTO_TEXT[spec.auto] || spec.auto)}. Ticking or unticking below switches to your own list.`;
  const toAuto = card.querySelector(".toAuto");
  if (toAuto) toAuto.onclick = (e) => {
    e.preventDefault();
    const auto = spec.auto || (key === "DBB1" ? "elseve80" : "uv23");
    editing.s.dbb[key] = { label: spec.label, auto };
    renderDbb(card);
  };
  const brand = card.querySelector(".fBrand");
  fillSelect(brand, "All brands", uniq(items.map((i) => i.brand)));
  fillSelect(card.querySelector(".fSub"), "All sub-brands", uniq(items.filter((i) => !brand.value || i.brand === brand.value).map((i) => i.sub)));
  fillSelect(card.querySelector(".fCat"), "All categories", uniq(items.map((i) => i.cat)));
  renderDbbList(card);
}

function dbbShown(card, items, isOn) {
  const q = card.querySelector(".dbbSearch").value.trim().toLowerCase();
  const br = card.querySelector(".fBrand").value, sub = card.querySelector(".fSub").value, cat = card.querySelector(".fCat").value;
  const onlyTicked = card.querySelector(".fTicked").checked;
  return items.filter((it) => (!br || it.brand === br) && (!sub || it.sub === sub) && (!cat || it.cat === cat) &&
    (!onlyTicked || isOn(it)) &&
    (!q || [it.lot, it.item, it.brand, it.sub, it.cat].some((v) => (v || "").toLowerCase().includes(q))))
    .sort((a, b) => (isOn(b) - isOn(a)) || a.lot.localeCompare(b.lot));
}

function setTicked(card, lots) {
  const { key, spec } = dbbState(card);
  editing.s.dbb[key] = { label: card.querySelector(".dbbLabel").value.trim() || spec.label, items: [...lots].sort(), auto: spec.auto };
  renderDbb(card);
}

function renderDbbList(card) {
  const { items, isOn } = dbbState(card);
  const list = card.querySelector(".dbbList"), count = card.querySelector(".dbbCount");
  if (!items.length) {
    list.innerHTML = `<div class="empty">No products yet. They show here after a file is processed on the Today page.</div>`;
    count.textContent = "";
    return;
  }
  const shown = dbbShown(card, items, isOn);
  count.textContent = `${items.filter(isOn).length} ticked · showing ${shown.length} of ${items.length}`;
  list.innerHTML = shown.length ? shown.map((it) => `<label class="${isOn(it) ? "on" : ""}"><input type="checkbox" data-lot="${esc(it.lot)}" ${isOn(it) ? "checked" : ""}>` +
    `<span>${esc(it.lot)}${it.item && it.item !== it.lot ? ` <span class="muted">(${esc(it.item)})</span>` : ""}` +
    `<span class="muted"> · ${esc(it.brand)}${it.sub ? " / " + esc(it.sub) : ""}</span></span><span class="pcs">${it.pcs != null ? int(it.pcs) + " pcs" : ""}</span></label>`).join("")
    : `<div class="empty">No product matches these filters.</div>`;
  list.querySelectorAll("input").forEach((box) => box.onchange = () => {
    const current = new Set(items.filter(isOn).map((it) => it.lot));
    box.checked ? current.add(box.dataset.lot) : current.delete(box.dataset.lot);
    setTicked(card, current);
  });
}

function wireDbbCards() {
  document.querySelectorAll(".card.dbb").forEach((card) => {
    card.querySelector(".dbbSearch").oninput = () => renderDbbList(card);
    card.querySelector(".fTicked").onchange = () => renderDbbList(card);
    card.querySelector(".fSub").onchange = () => renderDbbList(card);
    card.querySelector(".fCat").onchange = () => renderDbbList(card);
    card.querySelector(".fBrand").onchange = () => { card.querySelector(".fSub").value = ""; renderDbb(card); };
    card.querySelector(".dbbLabel").oninput = (e) => { if (editing) editing.s.dbb[card.dataset.key].label = e.target.value; };
    card.querySelector(".tickAll").onclick = () => {
      const { items, isOn } = dbbState(card);
      setTicked(card, new Set([...items.filter(isOn), ...dbbShown(card, items, isOn)].map((it) => it.lot)));
    };
    card.querySelector(".untickAll").onclick = () => {
      const { items, isOn } = dbbState(card);
      const drop = new Set(dbbShown(card, items, isOn).map((it) => it.lot));
      setTicked(card, new Set(items.filter(isOn).map((it) => it.lot).filter((l) => !drop.has(l))));
    };
  });
}

const PSR_COLS = [["sec", "Secondary (₹)"], ["dbb1", "DBB 1"], ["dbb2", "DBB 2"], ["tlsd", "TLSD"], ["eco", "ECO"], ["bill", "Bill cut"]];
let psrEdit = {}; // working copy of the month's salesman targets while on Settings (kept while switching salesman)

function distName(code) {
  const d = (load(KEY.items, {}).dists || []).find((x) => x.code === code);
  if (d) return d.name || titleCase(d.partner);
  const g = general(), partner = Object.keys(g.codes).find((k) => g.codes[k] === code);
  return partner ? titleCase(partner) : code;
}

function knownSalesmen() {
  // latest file first, then every salesman this browser has seen, then anyone with a saved target
  const out = [], seen = new Set();
  const add = (dist, name) => {
    const n = String(name || "").trim(), k = `${dist}|${n}`;
    if (n && !seen.has(k.toUpperCase())) { seen.add(k.toUpperCase()); out.push({ dist, name: n, key: k }); }
  };
  for (const r of load(KEY.items, {}).psr || []) add(r.dist, r.name);
  for (const r of general().salesmen || []) add(r.dist, r.name);
  for (const day of Object.values(record()).sort((x, y) => (x.date < y.date ? 1 : -1)))
    for (const r of day.salesmen || []) add(r.dist, r.name);
  for (const k of Object.keys(psrEdit)) { const [d, ...n] = k.split("|"); add(d, n.join("|")); }
  const order = [...new Set(out.map((r) => r.dist))];
  return out.sort((x, y) => order.indexOf(x.dist) - order.indexOf(y.dist));
}

function knownDists() {
  const fromFile = (load(KEY.items, {}).dists || []).map((d) => d.code);
  return [...new Set([...fromFile, ...Object.values(general().codes)])];
}

function addSalesman() {
  const name = $("psrAddName").value.trim(), dist = $("psrAddDist").value;
  if (!name || !dist) return;
  const g = general(), known = [...(g.salesmen || [])];
  if (!known.some((k) => k.dist === dist && k.name.trim().toUpperCase() === name.toUpperCase())) known.push({ dist, name });
  save(KEY.general, { ...g, salesmen: known });
  $("psrAddName").value = "";
  renderPsr();
  const hit = knownSalesmen().find((r) => r.dist === dist && r.name.toUpperCase() === name.toUpperCase());
  if (hit) { $("psrWho").value = hit.key; renderPsr(); }
}

function renderPsr() {
  const all = knownSalesmen(), who = $("psrWho"), what = $("psrWhat");
  const addSel = $("psrAddDist"), addCur = addSel.value;
  addSel.innerHTML = knownDists().map((c) => `<option value="${esc(c)}">${esc(distName(c))}</option>`).join("");
  if (addCur) addSel.value = addCur;
  const cur = who.value;
  who.innerHTML = `<option value="">All salesmen</option>` +
    all.map((r) => `<option value="${esc(r.key)}">${esc(distName(r.dist))} · ${esc(r.name)}</option>`).join("");
  who.value = all.some((r) => r.key === cur) ? cur : "";
  if (!all.length) {
    $("psrTargets").innerHTML = `<tr><td class="left muted psrNone">No salesmen yet. They show here after a file is processed on the Today page.</td></tr>`;
    $("psrSum").textContent = "";
    return;
  }
  const rows = who.value ? all.filter((r) => r.key === who.value) : all;
  const cols = what.value ? PSR_COLS.filter(([c]) => c === what.value) : PSR_COLS;
  let h = `<tr><th>Distributor</th><th style="text-align:left">Salesman</th>${cols.map(([, t]) => `<th>${t}</th>`).join("")}</tr>`;
  const seen = new Set();
  for (const r of rows) {
    const t = psrEdit[r.key] || {};
    h += `<tr><td class="dist">${seen.has(r.dist) ? "" : esc(distName(r.dist))}</td><td class="left">${esc(r.name)}</td>` +
      cols.map(([c]) => `<td><input type="number" min="0" step="1" class="psrIn" data-key="${esc(r.key)}" data-b="${c}" value="${esc(t[c] ?? "")}"></td>`).join("") + `</tr>`;
    seen.add(r.dist);
  }
  if (!who.value) h += `<tr class="sum"><td>Sum of salesmen</td><td></td>${cols.map(([c]) => `<td id="psrSum_${c}"></td>`).join("")}</tr>`;
  $("psrTargets").innerHTML = h;
  document.querySelectorAll(".psrIn").forEach((i) => (i.oninput = () => {
    const k = i.dataset.key, c = i.dataset.b;
    if (i.value === "") { if (psrEdit[k]) { delete psrEdit[k][c]; if (!Object.keys(psrEdit[k]).length) delete psrEdit[k]; } }
    else (psrEdit[k] = psrEdit[k] || {})[c] = i.value;
    psrSums();
  }));
  psrSums();
}

function psrSums() {
  const area = { sec: $("t_sec").value, dbb1: $("t_dbb1").value, dbb2: $("t_dbb2").value, tlsd: $("t_tlsd").value, eco: $("t_eco").value };
  const parts = [];
  for (const [c, label] of PSR_COLS) {
    const sum = Object.values(psrEdit).reduce((acc, x) => acc + (num(x[c]) || 0), 0);
    const txt = c === "sec" ? inr(sum) : int(sum);
    const cell = $(`psrSum_${c}`);
    if (cell) cell.textContent = txt;
    const areaTxt = !num(area[c]) ? "-" : c === "sec" ? inr(num(area[c]) * 1e5) : int(area[c]);  // area secondary is typed in lakh
    parts.push(`${label}: ${txt} of ${areaTxt}`);
  }
  $("psrSum").textContent = "Salesmen add up to: " + parts.join(" · ") + " (area targets above, not linked).";
}

function saveSettingsForm() {
  const s = editing.s;
  s.greeting = $("s_greeting").value.trim();
  s.hq = $("s_hq").value.trim();
  s.targets = { sec: $("t_sec").value, tlsd: $("t_tlsd").value, eco: $("t_eco").value, dbb1: $("t_dbb1").value, dbb2: $("t_dbb2").value };
  s.psr_targets = JSON.parse(JSON.stringify(psrEdit));
  s.layout = { earning: $("l_earn").value.trim(), pay1: $("l_pay1").value.trim(), pay2: $("l_pay2").value.trim() };
  document.querySelectorAll(".card.dbb").forEach((card) => {
    const k = card.dataset.key;
    s.dbb[k].label = card.querySelector(".dbbLabel").value.trim() || s.dbb[k].label;
  });
  storeSettings(editing.month, s);
  const g = general(), codes = {};
  document.querySelectorAll(".distCode").forEach((i) => { if (i.value.trim()) codes[i.dataset.partner.toUpperCase()] = i.value.trim(); });
  save(KEY.general, { ...g, codes: Object.keys(codes).length ? codes : g.codes, total_label: $("s_total").value.trim() || "Total" });
  editing.s = settingsFor(editing.month);
  $("settingsSaved").textContent = `Saved for ${monthName(editing.month)}.`;
  if (S.res && S.res.month === editing.month) { run(S.res.report_date); }
}

// ---------------------------------------------------------------- helpers + wiring
function download(blob, name) {
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
}
async function copyText(text, btn) {
  try { await navigator.clipboard.writeText(text); } catch {
    const t = document.createElement("textarea"); t.value = text; document.body.appendChild(t); t.select(); document.execCommand("copy"); t.remove();
  }
  const old = btn.textContent; btn.textContent = "Copied ✓"; setTimeout(() => (btn.textContent = old), 1500);
}
function setStatus(text, cls) { $("statusText").textContent = text; $("status").className = "status " + (cls || ""); }
function showError(t) { $("error").textContent = t; $("error").classList.remove("hidden"); }
function hideError() { $("error").classList.add("hidden"); }
function show(view) {
  document.querySelectorAll(".tab").forEach((b) => b.classList.toggle("active", b.dataset.view === view));
  document.querySelectorAll(".view").forEach((v) => v.classList.toggle("hidden", v.id !== "view-" + view));
  if (view === "month") renderMonth();
  if (view === "settings") { editing = null; renderSettings(); }
}

// one-time setup link: #setup=<base64 json {month, greeting, hq, targets, spark, dbb, codes, total_label, salesmen}>
function applySetupLink() {
  const m = location.hash.match(/^#setup=(.+)$/);
  if (!m) return;
  try {
    const cfg = JSON.parse(decodeURIComponent(escape(atob(decodeURIComponent(m[1])))));
    const month = cfg.month;
    const s = settingsFor(month);
    for (const k of ["greeting", "hq", "spark"]) if (cfg[k] != null) s[k] = cfg[k];
    if (cfg.targets) s.targets = { ...s.targets, ...cfg.targets };
    if (cfg.dbb) s.dbb = cfg.dbb;
    storeSettings(month, s);
    if (cfg.codes || cfg.total_label || cfg.salesmen) {
      const g = general(), known = [...(g.salesmen || [])];
      for (const r of cfg.salesmen || []) if (!known.some((k) => k.dist === r.dist && k.name.trim() === r.name.trim())) known.push(r);
      save(KEY.general, { ...g, codes: cfg.codes || g.codes, total_label: cfg.total_label || g.total_label, salesmen: known });
    }
  } catch (e) { console.warn("setup link ignored", e); }
  history.replaceState(null, "", location.pathname);
}

function wire() {
  document.querySelectorAll(".tab").forEach((b) => b.onclick = () => show(b.dataset.view));
  const drop = $("drop");
  $("file").onchange = (e) => takeFile(e.target.files[0]);
  ["dragenter", "dragover"].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add("over"); }));
  ["dragleave", "drop"].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove("over"); }));
  drop.addEventListener("drop", (e) => takeFile(e.dataTransfer.files[0]));
  $("reportDate").onchange = (e) => { try { run(e.target.value); } catch (err) { showError(err.message); } };
  $("spark").oninput = () => {
    if (!S.res) return;
    const st = settingsFor(S.res.month); st.spark = $("spark").value; storeSettings(S.res.month, st);
    renderToday(); saveSnapshot();
  };
  $("copyBtn").onclick = (e) => copyText($("message").textContent, e.target);
  $("xlsxBtn").onclick = () => {
    if (!S.outBytes) return;
    const base = S.fileName.replace(/\.xlsx$/i, "");
    download(new Blob([S.outBytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), `${base} - with Summary.xlsx`);
  };
  $("monthSel").onchange = renderMonth;
  $("exportBtn").onclick = exportRecord;
  $("exportBrands").onclick = exportBrandsCsv;
  $("brandDist").onchange = () => S.res && renderBrands(S.res);
  $("allProducts").onclick = () => { allProducts = !allProducts; toggled.clear(); S.res && renderBrands(S.res); };
  $("backupBtn").onclick = () => download(new Blob([JSON.stringify({ settings: allSettings(), record: record(), made: new Date().toISOString() }, null, 1)],
    { type: "application/json" }), `Sales summary backup ${new Date().toISOString().slice(0, 10)}.json`);
  $("restoreFile").onchange = async (e) => {
    const f = e.target.files[0]; if (!f) return;
    try {
      const b = JSON.parse(await f.text());
      save(KEY.settings, { ...allSettings(), ...(b.settings || {}) });
      save(KEY.record, { ...record(), ...(b.record || {}) });
      renderMonth(); alert("Backup restored.");
    } catch { alert("That file is not a backup from this tool."); }
  };
  $("setMonth").onchange = (e) => renderSettingsKeep(e.target.value);
  wireDbbCards();
  $("saveSettings").onclick = saveSettingsForm;
  $("copyPsr").onclick = () => {
    const all = allSettings(), cur = editing.month;
    const prev = Object.keys(all).filter((m) => m < cur && Object.keys(all[m].psr_targets || {}).length).sort().pop();
    if (!prev) { alert("No earlier month has salesman targets."); return; }
    psrEdit = JSON.parse(JSON.stringify(all[prev].psr_targets));
    renderPsr();
    $("settingsSaved").textContent = `Copied from ${monthName(prev)}. Click Save settings to keep them.`;
  };
  ["t_sec", "t_dbb1", "t_dbb2", "t_tlsd", "t_eco"].forEach((id) => $(id).addEventListener("input", psrSums));
  $("psrWho").onchange = renderPsr;
  $("psrAddBtn").onclick = addSalesman;
  $("psrAddName").onkeydown = (e) => { if (e.key === "Enter") addSalesman(); };
  $("psrWhat").onchange = renderPsr;
}
function renderSettingsKeep(m) { editing = { month: m }; renderSettings(); }

applySetupLink();
wire();
fetch(`products.json?v=${VER}`).then((r) => r.json()).then((j) => {
  S.catalog = j.items || [];
  if (editing && !$("view-settings").classList.contains("hidden")) document.querySelectorAll(".card.dbb").forEach(renderDbb);
}).catch(() => {});
$("hqLabel").textContent = settingsFor(new Date().toISOString().slice(0, 7)).hq;
S.ready = initPy().catch((e) => { setStatus("Could not start. Check the internet and reload.", "err"); throw e; });

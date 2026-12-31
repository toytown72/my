/**
 * COWAY TH - Monthly S&OP (sales forecast + inventory PSI)  v0.2
 * Container-bound to a Google Sheet. Owner = LC team Thai account (coway.co.th).
 *
 * Data structure (LC team rule)
 *  - Base data lives in SHARED Google Drive files. Each team member updates his/her own data file.
 *  - This app only READS them. Where to read = [Sources] tab (file URL/ID, tab, column names, owner, cycle).
 *  - Source with empty SheetId = read the local tab of the same name (fallback / test).
 *  - The app writes only its own tabs: Override, Snapshot, Decisions.
 *
 * Flow (every month)
 *  1. Data owners update the shared files (sales, stock, PO/inbound, item master)
 *  2. Open web app -> check data status + forecast / stock projection / cover months
 *  3. S&OP meeting -> adjust forecast (with reason), record decisions
 *  4. Press "Lock" -> forecast snapshot saved -> next month accuracy = actual vs locked forecast
 *
 * Rules: master data in sheets (no hard-coding) · never rename app tabs/headers · no mail
 */

const APP_VERSION = 'v0.2';

/** Data the app needs -> required fields (canonical names). Source columns are mapped to these in [Sources].ColumnMap */
const DATA_FIELDS = {
  Items:       ['Code', 'NameKO', 'NameTH', 'Category', 'LeadTimeM', 'TargetCoverM', 'Active'],
  SalesActual: ['Month', 'Code', 'Qty'],
  Stock:       ['AsOf', 'Code', 'Qty'],
  Inbound:     ['PONo', 'Code', 'ArriveMonth', 'Qty', 'Status'],
  SalesPlan:   ['Month', 'Code', 'Qty', 'Source'],
};
const REQUIRED = { Items: ['Code'], SalesActual: ['Month', 'Code', 'Qty'], Stock: ['Code', 'Qty'], Inbound: ['Code', 'ArriveMonth', 'Qty'], SalesPlan: ['Month', 'Code', 'Qty'] };

/** App tabs. Items/SalesActual/Stock/Inbound/SalesPlan here = local fallback when [Sources].SheetId is empty */
const TABS = {
  Settings:    ['Key', 'Value', 'Note'],
  Sources:     ['Data', 'SheetId', 'TabName', 'HeaderRow', 'ColumnMap', 'Filter', 'Owner', 'Cycle', 'Note'],
  Items:       ['Code', 'NameKO', 'NameTH', 'Category', 'LeadTimeM', 'TargetCoverM', 'Active'],
  SalesActual: ['Month', 'Code', 'Qty'],
  Stock:       ['AsOf', 'Code', 'Qty'],
  Inbound:     ['PONo', 'Code', 'ArriveMonth', 'Qty', 'Status'],
  SalesPlan:   ['Month', 'Code', 'Qty', 'Source'],
  Override:    ['Month', 'Code', 'Qty', 'Reason', 'By', 'At'],
  Snapshot:    ['LockMonth', 'Month', 'Code', 'Qty', 'LockedAt'],
  Decisions:   ['Date', 'Topic', 'Code', 'Decision', 'Owner', 'Due', 'Status'],
};

const DEFAULT_SETTINGS = [
  ['BaseMonth', '', 'First forecast month (yyyy-MM). Empty = month after the latest SalesActual month'],
  ['HistoryMonths', '6', 'Months of actual sales shown'],
  ['HorizonMonths', '6', 'Months to forecast'],
  ['DefaultTargetCoverM', '3', 'Target stock cover (months) when Items.TargetCoverM is empty'],
  ['DefaultLeadTimeM', '4', 'Lead time (months) when Items.LeadTimeM is empty (shared master may not have it)'],
  ['ExcessFactor', '1.5', 'Cover > target x this = EXCESS'],
  ['ShortCoverM', '1', 'Cover < this (within lead time) = SHORT'],
  ['LastLock', '', 'Auto: last lock time'],
];

/* ---------------- web app ---------------- */
function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('COWAY TH S&OP').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------------- helpers ---------------- */
function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}
function sheet_(n) { return ss_().getSheetByName(n); }
function tz_() { return ss_().getSpreadsheetTimeZone() || 'Asia/Bangkok'; }
function readTab_(name) {
  const sh = sheet_(name); if (!sh) throw new Error('Tab not found: ' + name + ' (run setup)');
  const v = sh.getDataRange().getValues(); const h = v.shift();
  return v.filter(r => r.join('') !== '').map((r, i) => { const o = { _row: i + 2 }; h.forEach((k, j) => o[k] = r[j]); return o; });
}
function settings_() { const o = {}; readTab_('Settings').forEach(r => o[r.Key] = r.Value); return o; }
function setSetting_(k, v) { const r = readTab_('Settings').find(x => x.Key === k); if (r) sheet_('Settings').getRange(r._row, 2).setValue(v); }
/** Any month-like value (Date, '2027-01', '2027/1', '2027-01-15') -> 'yyyy-MM' */
function ym_(v) {
  if (v === '' || v == null) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, tz_(), 'yyyy-MM');
  const m = String(v).match(/(\d{4})[-\/.](\d{1,2})/); return m ? m[1] + '-' + ('0' + m[2]).slice(-2) : '';
}

/* ---------------- shared data sources ---------------- */
/** 'https://docs.google.com/spreadsheets/d/XXXX/edit' or 'XXXX' -> 'XXXX' ; '' -> '' */
function sheetId_(v) { const s = String(v || '').trim(); const m = s.match(/\/d\/([a-zA-Z0-9_-]{20,})/); return m ? m[1] : s; }
/** 'Month=Order Month; Code=Material; Qty=Install Qty' -> {Month:'Order Month', ...} */
function parseMap_(s) {
  const o = {}; String(s || '').split(/[;\n]/).forEach(p => { const i = p.indexOf('='); if (i > 0) o[p.slice(0, i).trim()] = p.slice(i + 1).trim(); }); return o;
}
/** 'Country=TH; Status!=CANCEL' -> [{col, op, val}] (val compared as text, case-insensitive) */
function parseFilter_(s) {
  return String(s || '').split(/[;\n]/).map(p => p.trim()).filter(Boolean).map(p => {
    const m = p.match(/^(.+?)(!=|=)(.*)$/); return m ? { col: m[1].trim(), op: m[2], val: m[3].trim().toUpperCase() } : null;
  }).filter(Boolean);
}
/**
 * Read one data set from its source (shared file or local tab), mapped to canonical field names.
 * returns {rows:[{Field:value}], meta:{data, file, tab, owner, cycle, rows, latest, ok, err}}
 */
function readData_(key, srcRows, cache) {
  const src = (srcRows || readTab_('Sources')).find(r => r.Data === key) || { Data: key };
  const id = sheetId_(src.SheetId); const tab = String(src.TabName || key).trim();
  const hr = Math.max(1, Number(src.HeaderRow) || 1);
  const meta = { data: key, file: id ? '' : '(this file)', tab, owner: src.Owner || '', cycle: src.Cycle || '', rows: 0, latest: '', ok: true, err: '' };
  try {
    let book;
    if (!id) book = ss_();
    else { cache = cache || {}; book = cache[id] || (cache[id] = SpreadsheetApp.openById(id)); }
    if (id) meta.file = book.getName();
    const sh = book.getSheetByName(tab); if (!sh) throw new Error('tab "' + tab + '" not found');
    const v = sh.getDataRange().getValues(); if (v.length < hr) return { rows: [], meta };
    const head = v[hr - 1].map(h => String(h).trim()); const body = v.slice(hr);
    const map = parseMap_(src.ColumnMap);
    const idx = {}; DATA_FIELDS[key].forEach(f => { idx[f] = head.indexOf(map[f] || f); });
    const miss = REQUIRED[key].filter(f => idx[f] < 0);
    if (miss.length) throw new Error('column not found: ' + miss.map(f => (map[f] || f)).join(', '));
    const flt = parseFilter_(src.Filter).map(f => Object.assign(f, { i: head.indexOf(f.col) }));
    const badF = flt.filter(f => f.i < 0); if (badF.length) throw new Error('filter column not found: ' + badF.map(f => f.col).join(', '));
    const rows = [];
    body.forEach(r => {
      if (r.join('') === '') return;
      if (!flt.every(f => { const x = String(r[f.i]).trim().toUpperCase(); return f.op === '=' ? x === f.val : x !== f.val; })) return;
      const o = {}; DATA_FIELDS[key].forEach(f => o[f] = idx[f] >= 0 ? r[idx[f]] : '');
      if (String(o.Code).trim() === '') return;
      o.Code = String(o.Code).trim(); rows.push(o);
    });
    meta.rows = rows.length;
    const dk = { SalesActual: 'Month', Stock: 'AsOf', Inbound: 'ArriveMonth', SalesPlan: 'Month' }[key];
    if (dk) meta.latest = rows.map(r => key === 'Stock' ? dateStr_(r[dk]) : ym_(r[dk])).filter(Boolean).sort().pop() || '';
    return { rows, meta };
  } catch (e) {
    meta.ok = false; meta.err = String(e.message || e); return { rows: [], meta };
  }
}
function dateStr_(v) {
  if (v === '' || v == null) return '';
  const d = v instanceof Date ? v : new Date(v); return isNaN(d) ? '' : Utilities.formatDate(d, tz_(), 'yyyy-MM-dd');
}
function readAllSources_() {
  const srcRows = readTab_('Sources'); const cache = {}; const out = { meta: [] };
  Object.keys(DATA_FIELDS).forEach(k => { const r = readData_(k, srcRows, cache); out[k] = r.rows; out.meta.push(r.meta); });
  return out;
}

/* ---------------- read all + compute ---------------- */
function getAppData() {
  const S = readAllSources_();
  const raw = {
    cfg: settings_(),
    items: S.Items.map(r => ({ code: r.Code, ko: r.NameKO, th: r.NameTH, cat: r.Category,
      lt: Number(r.LeadTimeM) || 0, target: Number(r.TargetCoverM) || 0, active: String(r.Active).toUpperCase() !== 'N' })),
    sales: S.SalesActual.map(r => ({ m: ym_(r.Month), code: r.Code, q: Number(r.Qty) || 0 })),
    stock: S.Stock.map(r => ({ d: r.AsOf instanceof Date ? r.AsOf.getTime() : (new Date(r.AsOf).getTime() || 0), code: r.Code, q: Number(r.Qty) || 0 })),
    inbound: S.Inbound.filter(r => String(r.Status).toUpperCase() !== 'CANCEL')
      .map(r => ({ m: ym_(r.ArriveMonth), code: r.Code, q: Number(r.Qty) || 0, po: r.PONo })),
    plan: S.SalesPlan.map(r => ({ m: ym_(r.Month), code: r.Code, q: Number(r.Qty) || 0, src: r.Source })),
    ovr: readTab_('Override').map(r => ({ m: ym_(r.Month), code: String(r.Code), q: r.Qty === '' ? null : Number(r.Qty), reason: r.Reason, by: r.By })),
    snap: readTab_('Snapshot').map(r => ({ lock: ym_(r.LockMonth), m: ym_(r.Month), code: String(r.Code), q: Number(r.Qty) || 0 })),
    dec: readTab_('Decisions').map(r => ({ row: r._row, date: r.Date ? Utilities.formatDate(new Date(r.Date), tz_(), 'yyyy-MM-dd') : '',
      topic: r.Topic, code: String(r.Code || ''), decision: r.Decision, owner: r.Owner,
      due: r.Due ? Utilities.formatDate(new Date(r.Due), tz_(), 'yyyy-MM-dd') : '', status: r.Status })),
  };
  const out = compute_(raw);
  out.cfg.lastLock = raw.cfg.LastLock ? Utilities.formatDate(new Date(raw.cfg.LastLock), tz_(), 'dd/MM/yyyy HH:mm') : '';
  out.version = APP_VERSION;
  out.sources = S.meta;
  return out;
}

/** Pure calculation (no Google services) — tested outside Apps Script. */
function compute_(raw) {
  const C = raw.cfg;
  const H = Number(C.HistoryMonths) || 6, F = Number(C.HorizonMonths) || 6;
  const defT = Number(C.DefaultTargetCoverM) || 3, defLt = C.DefaultLeadTimeM === '' || C.DefaultLeadTimeM == null ? 4 : Number(C.DefaultLeadTimeM) || 0, exF = Number(C.ExcessFactor) || 1.5, shortC = Number(C.ShortCoverM) || 1;
  const addM = (ym, n) => { let [y, m] = ym.split('-').map(Number); m += n; y += Math.floor((m - 1) / 12); m = ((m - 1) % 12 + 12) % 12 + 1; return y + '-' + ('0' + m).slice(-2); };
  const lastActual = raw.sales.map(s => s.m).filter(Boolean).sort().pop() || '';
  const base = String(C.BaseMonth || '').match(/^\d{4}-\d{2}$/) ? C.BaseMonth : (lastActual ? addM(lastActual, 1) : '');
  if (!base) return { items: [], months: [], hist: [], kpi: {}, agenda: {}, dec: raw.dec, cfg: { base: '', empty: true } };
  const months = Array.from({ length: F }, (_, i) => addM(base, i));
  const hist = Array.from({ length: H }, (_, i) => addM(base, i - H));
  const key = (m, c) => m + '|' + c;
  const sum = (arr) => { const o = {}; arr.forEach(x => { if (x.m) o[key(x.m, x.code)] = (o[key(x.m, x.code)] || 0) + x.q; }); return o; };
  const S = sum(raw.sales), I = sum(raw.inbound), P = sum(raw.plan);
  const O = {}; raw.ovr.forEach(x => { if (x.m) O[key(x.m, x.code)] = x; });           // last row wins
  // stock = sum of all rows (warehouses/locations) on the latest date of each code
  const sd = {}; raw.stock.forEach(x => { if (sd[x.code] == null || x.d > sd[x.code]) sd[x.code] = x.d; });
  const stock = {}; raw.stock.forEach(x => { if (x.d === sd[x.code]) stock[x.code] = { q: (stock[x.code] ? stock[x.code].q : 0) + x.q }; });
  const hasData = {}; [raw.sales.filter(x => x.m >= addM(base, -H)), raw.inbound, raw.plan, raw.ovr].forEach(a => a.forEach(x => hasData[x.code] = true));
  Object.keys(stock).forEach(c => { if (stock[c].q) hasData[c] = true; });
  const seen = {};
  // locked forecast for the latest actual month (accuracy)
  const accM = lastActual; const lockFor = {};
  raw.snap.filter(x => x.m === accM).forEach(x => { if (!lockFor[x.code] || x.lock >= lockFor[x.code].lock) lockFor[x.code] = x; });
  // inbound before base month that has not arrived is shown as "late" (added to first month)
  const lateIn = {}; raw.inbound.forEach(x => { if (x.m && x.m < base) lateIn[x.code] = (lateIn[x.code] || 0) + x.q; });

  // shared master may have many items / duplicate rows: first row per code, only items with data in this horizon
  const items = raw.items.filter(it => it.active && !seen[it.code] && (seen[it.code] = true) && hasData[it.code]).map(it => {
    it = Object.assign({}, it, { lt: it.lt || defLt });
    const act = hist.map(m => S[key(m, it.code)] || 0);
    const l3 = act.slice(-3);
    const stat = l3.length === 3 ? Math.round(l3[2] * 0.5 + l3[1] * 0.3 + l3[0] * 0.2) : Math.round(l3.reduce((a, b) => a + b, 0) / (l3.length || 1));
    const open = stock[it.code] ? stock[it.code].q : 0;
    const target = it.target || defT;
    let bal = open;
    const rows = months.map((m, i) => {
      const o = O[key(m, it.code)], p = P[key(m, it.code)];
      const fc = o && o.q != null ? o.q : (p != null ? p : stat);
      const src = o && o.q != null ? 'ovr' : (p != null ? 'plan' : 'stat');
      const inb = (I[key(m, it.code)] || 0) + (i === 0 ? (lateIn[it.code] || 0) : 0);
      bal = bal + inb - fc;
      return { m, fc, src, inb, end: bal, reason: o ? o.reason || '' : '' };
    });
    rows.forEach((r, i) => {
      const nx = rows.slice(i + 1, i + 4).map(x => x.fc); while (nx.length < 3) nx.push(rows[rows.length - 1].fc);
      const avg = nx.reduce((a, b) => a + b, 0) / 3;
      r.cover = avg > 0 ? Math.round(r.end / avg * 10) / 10 : (r.end > 0 ? 99 : 0);
    });
    const win = rows.slice(0, Math.max(1, Math.min(rows.length, it.lt + 1)));
    const short = win.some(r => r.end < 0 || r.cover < shortC);
    const excess = !short && rows.slice(0, 3).every(r => r.cover > target * exF);
    const status = short ? 'short' : excess ? 'excess' : 'ok';
    // suggested order (reference): arrival month = base + lead time
    const k = Math.min(it.lt, rows.length - 1);
    const before = k > 0 ? rows[k - 1].end : open;
    const need = rows[k].fc + target * (rows.slice(k + 1, k + 4).reduce((a, r) => a + r.fc, 0) / Math.max(1, rows.slice(k + 1, k + 4).length || 1));
    const sugg = Math.max(0, Math.round(need - before - rows[k].inb));
    const lf = lockFor[it.code]; const a = S[key(accM, it.code)] || 0;
    const acc = lf ? Math.max(0, 1 - Math.abs(a - lf.q) / Math.max(a, 1)) : null;
    return { code: it.code, ko: it.ko, th: it.th, cat: it.cat, lt: it.lt, target, open, act, stat, rows, status,
      sugg, sugMonth: rows[k].m, acc, accA: a, accF: lf ? lf.q : null };
  });

  // KPI
  const totStock = items.reduce((a, x) => a + x.open, 0);
  const totFc3 = items.reduce((a, x) => a + x.rows.slice(0, 3).reduce((b, r) => b + r.fc, 0), 0) / 3;
  const withAcc = items.filter(x => x.acc != null);
  const sA = withAcc.reduce((a, x) => a + x.accA, 0), sE = withAcc.reduce((a, x) => a + Math.abs(x.accA - x.accF), 0);
  const kpi = {
    items: items.length, stock: totStock, cover: totFc3 > 0 ? Math.round(totStock / totFc3 * 10) / 10 : null,
    short: items.filter(x => x.status === 'short').length, excess: items.filter(x => x.status === 'excess').length,
    acc: withAcc.length ? Math.max(0, Math.round((1 - sE / Math.max(sA, 1)) * 1000) / 10) : null, accMonth: accM,
  };
  const agenda = {
    short: items.filter(x => x.status === 'short').sort((a, b) => Math.min(...a.rows.map(r => r.end)) - Math.min(...b.rows.map(r => r.end))).slice(0, 10).map(x => x.code),
    excess: items.filter(x => x.status === 'excess').sort((a, b) => b.rows[2].cover - a.rows[2].cover).slice(0, 10).map(x => x.code),
    miss: withAcc.filter(x => x.acc < 0.7).sort((a, b) => a.acc - b.acc).slice(0, 10).map(x => x.code),
  };
  return { items, months, hist, kpi, agenda, dec: raw.dec,
    cfg: { base, lastActual, defT, exF, shortC } };
}

/* ---------------- write ---------------- */
/** list: [{m:'2027-01', code, qty (number|''), reason}] — '' clears the override */
function saveOverride(list) {
  const sh = sheet_('Override'); const user = Session.getActiveUser().getEmail(); const now = new Date();
  const rows = readTab_('Override');
  (list || []).forEach(x => {
    const ex = rows.find(r => ym_(r.Month) === x.m && String(r.Code) === String(x.code));
    const val = [x.m, String(x.code), x.qty === '' || x.qty == null ? '' : Number(x.qty), x.reason || '', user, now];
    if (ex) sh.getRange(ex._row, 1, 1, 6).setValues([val]); else sh.appendRow(val);
  });
  sh.getRange('A:A').setNumberFormat('@');
  return getAppData();
}
function saveDecision(d) {
  const sh = sheet_('Decisions');
  const val = [d.date || new Date(), d.topic || '', d.code || '', d.decision || '', d.owner || '', d.due || '', d.status || 'OPEN'];
  if (d.row) sh.getRange(d.row, 1, 1, 7).setValues([val]); else sh.appendRow(val);
  return getAppData();
}
/** Save the current final forecast of all items as this month's locked forecast */
function lockForecast() {
  const d = getAppData(); if (!d.months.length) throw new Error('No data');
  const now = new Date(); const lock = d.cfg.base;
  const sh = sheet_('Snapshot');
  const keep = readTab_('Snapshot').filter(r => ym_(r.LockMonth) !== lock);          // re-lock same month = replace
  const rows = keep.map(r => [ym_(r.LockMonth), ym_(r.Month), String(r.Code), r.Qty, r.LockedAt]);
  d.items.forEach(it => it.rows.forEach(r => rows.push([lock, r.m, it.code, r.fc, now])));
  sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 5).clearContent();
  if (rows.length) { sh.getRange(2, 1, rows.length, 5).setNumberFormat('@').setValues(rows.map(r => r.map(String))); }
  setSetting_('LastLock', now);
  return getAppData();
}

/* ---------------- check ---------------- */
function diagnose() {
  const log = [];
  ['Settings', 'Sources', 'Override', 'Snapshot', 'Decisions'].forEach(n => { if (!sheet_(n)) log.push('App tab MISSING: ' + n + ' (run setup)'); });
  const S = readAllSources_();
  S.meta.forEach(m => log.push((m.ok ? 'OK   ' : 'ERROR') + ' ' + m.data + ' <- ' + m.file + ' / ' + m.tab +
    ' : ' + (m.ok ? m.rows + ' rows, latest ' + (m.latest || '-') : m.err) + (m.owner ? ' [' + m.owner + ']' : '')));
  const codes = new Set(S.Items.map(r => r.Code));
  ['SalesActual', 'Stock', 'Inbound', 'SalesPlan'].forEach(n => {
    const bad = [...new Set(S[n].map(r => r.Code).filter(x => !codes.has(x)))];
    if (bad.length) log.push(n + ' codes not in Items (' + bad.length + '): ' + bad.slice(0, 15).join(', '));
  });
  const badM = S.SalesActual.filter(r => !ym_(r.Month)).length;
  if (badM) log.push('SalesActual rows with unreadable Month: ' + badM);
  const d = getAppData();
  log.push('BaseMonth = ' + (d.cfg.base || '(none — SalesActual empty?)') + ' / latest actual = ' + (d.cfg.lastActual || '-'));
  log.push('Items shown = ' + d.items.length + ' / SHORT ' + (d.kpi.short || 0) + ' / EXCESS ' + (d.kpi.excess || 0));
  Logger.log(log.join('\n'));
  return log.join('\n');
}

/* ---------------- setup (never overwrites existing tabs) ---------------- */
function setup() {
  const ss = ss_();
  Object.keys(TABS).forEach(name => {
    if (ss.getSheetByName(name)) return;
    const sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, TABS[name].length).setValues([TABS[name]]).setFontWeight('bold').setBackground('#EEF1F6');
    sh.setFrozenRows(1);
    if (['SalesActual', 'Inbound', 'SalesPlan', 'Override', 'Snapshot'].includes(name)) sh.getRange('A:A').setNumberFormat('@');
    if (name === 'Inbound') sh.getRange('C:C').setNumberFormat('@');
    if (name === 'Settings') sh.getRange(2, 1, DEFAULT_SETTINGS.length, 3).setValues(DEFAULT_SETTINGS);
    if (name === 'Sources') {
      // SheetId empty = local tab (sample). Replace with the shared Drive file URL when the data owner is ready.
      sh.getRange(2, 1, 5, 9).setValues([
        ['Items', '', 'Items', 1, '', '', '(owner)', 'when new item', 'Item master (shared). Map columns if names differ'],
        ['SalesActual', '', 'SalesActual', 1, '', '', '(owner)', 'monthly, by day 3', 'Sales actual. Daily rows OK (summed by month)'],
        ['Stock', '', 'Stock', 1, '', '', '(owner)', 'weekly / before S&OP', 'Stock. Rows on latest date per code are summed'],
        ['Inbound', '', 'Inbound', 1, '', 'Status!=CANCEL', '(owner)', 'weekly', 'PO Information (arrival month)'],
        ['SalesPlan', '', 'SalesPlan', 1, '', '', '(owner)', 'monthly (optional)', 'Sales plan / promotion'],
      ]);
      sh.getRange('B:B').setNumberFormat('@');
    }
    if (name === 'Items') sh.getRange(2, 1, 3, 7).setValues([
      ['113152', '정수기 CHP-264L', 'เครื่องกรองน้ำ CHP-264L', 'Product', 4, 3, 'Y'],
      ['4101191', '공기청정기 AP-2425H', 'เครื่องฟอกอากาศ AP-2425H', 'Product', 4, 3, 'Y'],
      ['781018', '필터 세트 CWD1209077', 'ชุดไส้กรอง CWD1209077', 'Filter', 3, 2, 'Y']]);
    if (name === 'SalesActual') {
      const rows = []; const base = new Date(); base.setDate(1);
      for (let i = 6; i >= 1; i--) {
        const d = new Date(base.getFullYear(), base.getMonth() - i, 1); const m = Utilities.formatDate(d, tz_(), 'yyyy-MM');
        rows.push([m, '113152', 900 + i * 20], [m, '4101191', 300 + (i % 3) * 40], [m, '781018', 2500 + i * 50]);
      }
      sh.getRange(2, 1, rows.length, 3).setValues(rows);
    }
    if (name === 'Stock') sh.getRange(2, 1, 3, 3).setValues([[new Date(), '113152', 2600], [new Date(), '4101191', 2100], [new Date(), '781018', 3000]]);
    if (name === 'Inbound') {
      const m1 = Utilities.formatDate(new Date(new Date().getFullYear(), new Date().getMonth() + 1, 1), tz_(), 'yyyy-MM');
      sh.getRange(2, 1, 2, 5).setValues([['PO-SAMPLE-1', '113152', m1, 1200, 'SHIPPED'], ['PO-SAMPLE-2', '781018', m1, 5000, 'PLAN']]);
    }
  });
  const s1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('ชีต1') || ss.getSheetByName('시트1');
  if (s1 && ss.getSheets().length > 1 && s1.getLastRow() === 0) ss.deleteSheet(s1);
  return 'Setup done ' + APP_VERSION + ' — sample rows added (delete them before real use)';
}

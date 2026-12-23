/**
 * Logistics Cost Verification Web App — Coway Thailand LC Team   (v0.1)
 * ---------------------------------------------------------------------------
 * Same rules as HQ "Export Freight Verification" (freight.gl.scm.coway.do),
 * rebuilt for Thailand: CJ invoices (transport · storage · handling · duty/VAT advance)
 * are compared line by line with the contract rate table and customs declarations.
 * HQ rules kept: tolerance ±0% (rounding only) · VAT per rate · per-container / fixed-per-BL units
 * · invoice-name -> standard item mapping · "verification excluded" items · per-shipment confirmed
 * amounts · common-rate fallback and duplicate-rate warnings · exception / cause tag · month close.
 *
 *   Upload invoice  ->  Verify (contract rate x qty)  ->  OK / OVER / UNDER / UNMATCHED / DUPLICATE / EXCLUDED
 *   ->  Exception / cause tag  ->  Month close  ->  Correction mail DRAFT to CJ
 *
 * Container-bound Apps Script: create it from the Google Sheet
 * (Extensions > Apps Script), paste Code.gs + Index.html + appsscript.json.
 * First run (from the editor):  setup()   -> creates all tabs with SAMPLE data
 * Deploy:                       Deploy > New deployment > Web app
 *
 * Rules (do not change without LC Manager approval):
 *  - Mails are NEVER sent automatically. The app only creates Gmail DRAFTS.
 *  - Mails to CJ are written in Thai.
 *  - Contract rates, tolerance and all master data live in the sheet tabs, not in the code.
 *  - A closed month cannot be uploaded / verified again until an admin reopens it.
 */

const APP_VERSION = 'v0.1';

// Sheet tab names and headers (row 1). Change headers only together with the code.
const TABS = {
  Settings:   ['Key', 'Value', 'Note'],
  Rates:      ['RateId', 'Vendor', 'Category', 'ItemCode', 'NameKO', 'NameTH', 'Origin', 'Dest', 'Vehicle',
               'Unit', 'UnitPrice', 'MinCharge', 'Vat', 'ValidFrom', 'ValidTo', 'Remark'],
  ItemMap:    ['Vendor', 'InvoiceText', 'ItemCode', 'Action', 'Note'],
  RefAmounts: ['RefNo', 'ItemCode', 'AmountTHB', 'Vat', 'Note'],
  Charges:    ['ChargeId', 'YM', 'Vendor', 'InvoiceNo', 'RefNo', 'Date', 'Category', 'ItemCode', 'Description',
               'Origin', 'Dest', 'Vehicle', 'Qty', 'Unit', 'ChargedTHB', 'UploadedAt', 'UploadedBy'],
  Customs:    ['DeclNo', 'BL', 'DeclDate', 'DutyTHB', 'VatTHB', 'OtherTHB', 'UploadedAt', 'UploadedBy'],
  Results:    ['ChargeId', 'YM', 'Vendor', 'InvoiceNo', 'RefNo', 'Date', 'Category', 'ItemCode', 'Description',
               'Qty', 'Unit', 'ChargedTHB', 'ExpectedTHB', 'DiffTHB', 'DiffPct', 'Verdict', 'Reason',
               'RateId', 'Basis', 'Warn', 'VerifiedAt'],
  Exceptions: ['Time', 'User', 'ChargeId', 'YM', 'Type', 'Note'],
  MonthClose: ['YM', 'Status', 'ClosedAt', 'ClosedBy', 'Lines', 'ChargedTHB', 'ExpectedTHB', 'OverTHB',
               'UnderTHB', 'UnmatchedTHB', 'Note'],
  Log:        ['Time', 'User', 'Action', 'YM', 'Detail'],
};

const CATEGORIES = ['TRANSPORT', 'STORAGE', 'HANDLING', 'DUTY_VAT', 'OTHER'];

/* =========================================================================
 * Web app entry + sheet helpers
 * ========================================================================= */
function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('Logistics Cost Check — Coway Thailand LC')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

function sheet_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh) throw new Error('Missing tab: ' + name + ' — run setup() first');
  return sh;
}

/** Reads a tab as an array of objects keyed by header. */
function readTab_(name) {
  const v = sheet_(name).getDataRange().getValues();
  const head = v.shift();
  return v.filter(r => r.join('') !== '').map((r, i) => {
    const o = { _row: i + 2 };
    head.forEach((h, j) => o[h] = r[j]);
    return o;
  });
}

function appendRows_(name, rows) {
  if (!rows.length) return;
  const sh = sheet_(name);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

/** Deletes every data row whose column `col` passes test(value). Rewrites the tab once (fast). */
function deleteWhere_(name, col, test) {
  const sh = sheet_(name);
  const v = sh.getDataRange().getValues();
  const head = v.shift();
  const c = head.indexOf(col);
  const keep = v.filter(r => !test(r[c]));
  const removed = v.length - keep.length;
  if (!removed) return 0;
  if (v.length) sh.getRange(2, 1, v.length, head.length).clearContent();
  if (keep.length) sh.getRange(2, 1, keep.length, head.length).setValues(keep);
  return removed;
}

function settings_() {
  const o = {};
  readTab_('Settings').forEach(r => o[r.Key] = r.Value);
  return o;
}

function user_() { return Session.getActiveUser().getEmail() || 'unknown'; }

function log_(action, ym, detail) {
  appendRows_('Log', [[new Date(), user_(), action, ym || '', String(detail || '').slice(0, 500)]]);
}

function isAdmin_() {
  const admins = String(settings_().AdminEmails || '').toLowerCase().split(/[,;\s]+/).filter(String);
  return !admins.length || admins.indexOf(user_().toLowerCase()) >= 0;
}

/* =========================================================================
 * Pure helpers (no Apps Script services — tested offline)
 * ========================================================================= */
function norm_(s) { return String(s == null ? '' : s).trim().toUpperCase().replace(/\s+/g, ''); }

function num_(v) {
  if (typeof v === 'number') return v;
  const s = String(v == null ? '' : v).replace(/[,\s฿]/g, '').replace(/THB/i, '');
  if (s === '' || s === '-') return 0;
  const n = Number(s.replace(/^\((.*)\)$/, '-$1'));   // (1,000) -> -1000
  return isNaN(n) ? 0 : n;
}

/** Date | 'yyyy-mm-dd' | 'dd/mm/yyyy' | serial -> Date. Thai Buddhist years (>2400) are converted (-543). */
function toDate_(v) {
  if (v === '' || v == null) return null;
  let d = null;
  if (Object.prototype.toString.call(v) === '[object Date]') d = new Date(v.getTime());
  else if (typeof v === 'number') d = new Date(Math.round((v - 25569) * 864e5));   // Excel serial
  else {
    const s = String(v).trim();
    let m = s.match(/^(\d{4})[-./](\d{1,2})[-./](\d{1,2})/);
    if (m) d = new Date(+m[1], +m[2] - 1, +m[3]);
    else if ((m = s.match(/^(\d{1,2})[-./](\d{1,2})[-./](\d{4})/))) d = new Date(+m[3], +m[2] - 1, +m[1]);
  }
  if (!d || isNaN(d)) return null;
  if (d.getFullYear() > 2400) d.setFullYear(d.getFullYear() - 543);
  d.setHours(0, 0, 0, 0);
  return d;
}

function ymd_(d) {
  if (!d) return '';
  return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2);
}

function round2_(n) { return Math.round(n * 100) / 100; }

/**
 * Core verification. Pure function: same input -> same output (audit-safe).
 *  charges   : rows of the Charges tab (objects)
 *  rates     : rows of the Rates tab
 *  customs   : rows of the Customs tab
 *  cfg       : { tolPct, tolThb, vatPct }
 *  priorKeys : Set of duplicate keys already billed in OTHER months (optional)
 *  maps      : { itemMap: ItemMap rows, refAmounts: RefAmounts rows } (optional)
 * Returns one result object per charge line.
 *
 * Order (same as HQ):  item-name mapping -> excluded item -> duplicate -> per-shipment confirmed amount
 *                      -> duty/VAT vs customs -> contract rate (specific first, common-rate fallback)
 */
function verifyCore_(charges, rates, customs, cfg, priorKeys, maps) {
  const tolPct = Number(cfg.tolPct) || 0, tolThb = Number(cfg.tolThb) || 0;
  const vatPct = cfg.vatPct === undefined ? 7 : Number(cfg.vatPct) || 0;
  priorKeys = priorKeys || new Set();
  maps = maps || {};
  const yes = v => ['Y', 'YES', 'TRUE', '1', 'O'].indexOf(norm_(v)) >= 0;

  // Invoice wording -> standard item code (HQ: forwarder item name -> std name). '*' at the end = prefix match.
  const IM = (maps.itemMap || []).map(m => ({ vendor: norm_(m.Vendor), text: norm_(m.InvoiceText),
    code: norm_(m.ItemCode), action: norm_(m.Action) || 'MAP', note: String(m.Note || '') })).filter(m => m.text);
  const mapItem = (vendor, s) => {
    const k = norm_(s);
    if (!k) return null;
    return IM.find(m => (!m.vendor || m.vendor === vendor) &&
      (m.text.slice(-1) === '*' ? k.indexOf(m.text.slice(0, -1)) === 0 : m.text === k)) || null;
  };

  const refAmt = {};
  (maps.refAmounts || []).forEach(a => {
    refAmt[norm_(a.RefNo) + '|' + norm_(a.ItemCode)] = { amt: num_(a.AmountTHB), vat: yes(a.Vat), note: String(a.Note || '') };
  });

  const decl = {};
  customs.forEach(c => {
    const rec = { duty: num_(c.DutyTHB), vat: num_(c.VatTHB), other: num_(c.OtherTHB), no: c.DeclNo, bl: c.BL };
    if (norm_(c.DeclNo)) decl[norm_(c.DeclNo)] = rec;
    if (norm_(c.BL)) decl[norm_(c.BL)] = rec;
  });

  const R = rates.map((r, i) => ({
    row: i, id: String(r.RateId), vendor: norm_(r.Vendor), cat: norm_(r.Category), item: norm_(r.ItemCode),
    origin: norm_(r.Origin), dest: norm_(r.Dest), veh: norm_(r.Vehicle), unit: norm_(r.Unit),
    priceRaw: r.UnitPrice, price: num_(r.UnitPrice), min: num_(r.MinCharge), vat: yes(r.Vat),
    from: toDate_(r.ValidFrom), to: toDate_(r.ValidTo),
  }));

  const seen = {};
  return charges.map(c => {
    const cv = norm_(c.Vendor);
    const out = {
      ChargeId: c.ChargeId, YM: c.YM, Vendor: c.Vendor, InvoiceNo: c.InvoiceNo, RefNo: c.RefNo,
      Date: ymd_(toDate_(c.Date)), Category: norm_(c.Category), ItemCode: norm_(c.ItemCode),
      Description: c.Description || '', Qty: num_(c.Qty), Unit: norm_(c.Unit), ChargedTHB: num_(c.ChargedTHB),
      ExpectedTHB: '', DiffTHB: '', DiffPct: '', Verdict: 'UNMATCHED', Reason: '', RateId: '', Basis: '', Warn: '',
    };
    const warn = [];
    const fin = () => { out.Warn = warn.join(' | '); return out; };

    // 0) Item-name mapping / excluded items
    const knownCode = R.some(r => r.item === out.ItemCode);
    const mp = (!knownCode && mapItem(cv, c.ItemCode)) || (!knownCode && mapItem(cv, c.Description)) || mapItem(cv, c.ItemCode);
    if (mp && mp.action === 'EXCLUDE') {
      out.Verdict = 'EXCLUDED'; out.Reason = 'EXCLUDE_ITEM';
      out.Basis = '"' + (c.ItemCode || c.Description) + '" = actual-cost / one-off item, no fixed rate' + (mp.note ? ' (' + mp.note + ')' : '');
      return fin();
    }
    if (mp && mp.code && mp.code !== out.ItemCode) {
      warn.push('Item "' + (c.ItemCode || c.Description) + '" mapped to ' + mp.code);
      out.ItemCode = mp.code;
    }
    if (!out.Category) {
      const r0 = R.find(r => r.item === out.ItemCode);
      out.Category = r0 ? r0.cat : 'OTHER';
    }

    // 1) Duplicate billing: same vendor + ref + item + qty + amount, in another invoice line
    const dk = [cv, norm_(c.RefNo), out.ItemCode, out.Qty, out.ChargedTHB].join('|');
    if (norm_(c.RefNo) && (seen[dk] || priorKeys.has(dk))) {
      out.Verdict = 'DUPLICATE';
      out.Reason = 'DUP';
      out.Basis = 'Same Ref/Item/Qty/Amount already billed' + (seen[dk] ? ' (invoice ' + seen[dk] + ')' : ' (earlier month)');
      out.ExpectedTHB = 0; out.DiffTHB = out.ChargedTHB; out.DiffPct = '';
      return fin();
    }
    if (norm_(c.RefNo)) seen[dk] = c.InvoiceNo || '-';

    // 2) Per-shipment confirmed amount (HQ "건별 확정금액")
    const ra = refAmt[norm_(c.RefNo) + '|' + out.ItemCode];
    if (ra) {
      const exp = ra.vat ? ra.amt * (1 + vatPct / 100) : ra.amt;
      out.RateId = 'REF:' + c.RefNo;
      out.Basis = 'Confirmed amount for ' + c.RefNo + ' ' + ra.amt + (ra.vat ? ' · VAT incl. (×' + (1 + vatPct / 100) + ')' : '')
        + ' = ' + round2_(exp) + (ra.note ? ' (' + ra.note + ')' : '');
      return fin(judge_(out, exp, out.ChargedTHB, tolPct, tolThb));
    }

    // 3) Duty / VAT advance -> must equal the customs declaration
    if (out.Category === 'DUTY_VAT') {
      const d = decl[norm_(c.RefNo)];
      if (!d) { out.Reason = 'NO_DECL'; out.Basis = 'Declaration / BL "' + (c.RefNo || '') + '" not in Customs tab'; return fin(); }
      const part = out.ItemCode.indexOf('VAT') >= 0 && out.ItemCode.indexOf('DUTY') < 0 ? 'vat'
                 : out.ItemCode.indexOf('DUTY') >= 0 && out.ItemCode.indexOf('VAT') < 0 ? 'duty' : 'total';
      const exp = part === 'vat' ? d.vat : part === 'duty' ? d.duty : d.duty + d.vat + d.other;
      out.Basis = 'Customs ' + (d.no || d.bl) + ' ' + part.toUpperCase() + ' = ' + exp;
      out.RateId = 'DECL:' + (d.no || d.bl);
      return fin(judge_(out, exp, out.ChargedTHB, tolPct, tolThb));
    }

    // 4) Contract rate x qty (most specific rate wins; blank rate field = any)
    const date = toDate_(c.Date);
    const co = norm_(c.Origin), cd = norm_(c.Dest), ch = norm_(c.Vehicle);
    const byItem = R.filter(r => r.item === out.ItemCode && (!r.vendor || r.vendor === cv));
    if (!byItem.length) { out.Reason = 'NO_ITEM'; out.Basis = 'Item code "' + out.ItemCode + '" not in Rates'; return fin(); }
    const inPeriod = byItem.filter(r => (!r.from || !date || r.from <= date) && (!r.to || !date || r.to >= date));
    if (!inPeriod.length) { out.Reason = 'NO_PERIOD'; out.Basis = 'No rate valid on ' + out.Date; return fin(); }
    const onRoute = inPeriod.filter(r => (!r.origin || r.origin === co) && (!r.dest || r.dest === cd) && (!r.veh || r.veh === ch));
    if (!onRoute.length) {
      const needRoute = inPeriod.some(r => r.origin || r.dest) && !co && !cd;
      out.Reason = needRoute ? 'NO_ROUTE_INFO' : 'NO_ROUTE';
      out.Basis = needRoute ? 'Invoice has no origin/destination — cannot match a route rate (upload the detail sheet)'
        : 'No rate for ' + [co || '-', cd || '-', ch || '-'].join(' / ') + ' (origin/dest/vehicle)';
      return fin();
    }
    const score = r => (r.vendor ? 1 : 0) + (r.origin ? 1 : 0) + (r.dest ? 1 : 0) + (r.veh ? 1 : 0);
    onRoute.sort((a, b) => score(b) - score(a) || ((b.from || 0) - (a.from || 0)) || (b.row - a.row));
    const best = onRoute[0];
    const same = r => score(r) === score(best) && +(r.from || 0) === +(best.from || 0) && r.vendor === best.vendor
      && r.origin === best.origin && r.dest === best.dest && r.veh === best.veh;
    if (onRoute.length > 1 && same(onRoute[1])) warn.push('Duplicate rate rows for the same condition — last row ' + best.id + ' used, clean up Rates');
    ['origin', 'dest', 'veh'].forEach(f => {
      if (!best[f] && inPeriod.some(r => r[f])) warn.push('No ' + f + '-specific rate matched — common rate ' + best.id + ' used');
    });
    if (best.priceRaw === '' || best.priceRaw == null) {
      out.Verdict = 'EXCLUDED'; out.Reason = 'NO_PRICE'; out.RateId = best.id;
      out.Basis = best.id + ' has no unit price';
      return fin();
    }
    if (out.Unit && best.unit && best.unit !== 'FIXED' && out.Unit !== best.unit) {
      out.Reason = 'UNIT'; out.RateId = best.id;
      out.Basis = 'Unit ' + out.Unit + ' ≠ contract unit ' + best.unit;
      return fin();
    }
    const qty = best.unit === 'FIXED' ? 1 : out.Qty;
    let exp = Math.max(best.price * qty, best.min || 0);
    const vatMul = best.vat ? 1 + vatPct / 100 : 1;
    exp = exp * vatMul;
    out.RateId = best.id;
    out.Basis = best.id + ': ' + best.price + (best.unit === 'FIXED' ? ' fixed per Ref' : ' x ' + out.Qty + (best.unit ? ' ' + best.unit : ''))
      + (best.min && best.price * qty < best.min ? ' (min charge ' + best.min + ')' : '')
      + (best.vat ? ' · VAT incl. (×' + vatMul + ')' : ' · no VAT') + ' = ' + round2_(exp);
    return fin(judge_(out, exp, out.ChargedTHB, tolPct, tolThb));
  });
}

function judge_(out, expected, charged, tolPct, tolThb) {
  const diff = round2_(charged - expected);
  const tol = Math.max(Math.abs(expected) * tolPct / 100, tolThb);
  out.ExpectedTHB = round2_(expected);
  out.DiffTHB = diff;
  out.DiffPct = expected ? round2_(diff / expected * 100) : '';
  out.Verdict = Math.abs(diff) <= tol ? 'OK' : diff > 0 ? 'OVER' : 'UNDER';
  out.Reason = out.Verdict === 'OK' ? '' : 'DIFF';
  out.Basis += ' vs charged ' + round2_(charged) + ' = diff ' + diff + ' (tolerance ±' + tolPct + '% / ' + tolThb + ' THB)';
  return out;
}

function cfgFromSettings_(s) {
  const n = (v, d) => v === '' || v == null ? d : Number(v);
  return { tolPct: n(s.TolerancePct, 0), tolThb: n(s.ToleranceTHB, 1), vatPct: n(s.ServiceVatPct, 7) };
}

/* =========================================================================
 * Month status
 * ========================================================================= */
function closedMonths_() {
  const o = {};
  readTab_('MonthClose').forEach(r => { if (String(r.Status).toUpperCase() === 'CLOSED') o[String(r.YM)] = r; });
  return o;
}

function assertOpen_(ym) {
  if (closedMonths_()[ym]) throw new Error('Month ' + ym + ' is CLOSED. Ask an admin to reopen it first.');
}

function ymStr_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, 'Asia/Bangkok', 'yyyy-MM');
  return String(v || '').slice(0, 7);
}

/* =========================================================================
 * Upload  (payload: {kind:'charges'|'customs', ym, vendor, rows:[{...}], replace:bool})
 * The screen parses Excel/CSV in the browser and sends rows mapped to our headers.
 * ========================================================================= */
function uploadData(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const now = new Date(), who = user_();
    const rows = payload.rows || [];
    if (!rows.length) throw new Error('No rows');

    if (payload.kind === 'customs') {
      const nos = new Set(rows.map(r => norm_(r.DeclNo || r.BL)));
      const removed = deleteWhere_('Customs', 'DeclNo', v => nos.has(norm_(v)));   // re-upload replaces
      appendRows_('Customs', rows.map(r => [r.DeclNo || '', r.BL || '', toDate_(r.DeclDate) || '',
        num_(r.DutyTHB), num_(r.VatTHB), num_(r.OtherTHB), now, who]));
      log_('UPLOAD_CUSTOMS', '', rows.length + ' rows, replaced ' + removed);
      return { added: rows.length, replaced: removed };
    }

    const ym = String(payload.ym || '').slice(0, 7);
    if (!/^\d{4}-\d{2}$/.test(ym)) throw new Error('Select the billing month (YYYY-MM)');
    assertOpen_(ym);
    const vendor = String(payload.vendor || '').trim() || 'CJ';

    // Same invoice number already uploaded?
    const invs = new Set(rows.map(r => norm_(r.InvoiceNo)).filter(String));
    const exist = readTab_('Charges').filter(r => invs.has(norm_(r.InvoiceNo)) && norm_(r.Vendor) === norm_(vendor));
    if (exist.length && !payload.replace) {
      const months = [...new Set(exist.map(r => ymStr_(r.YM)))];
      return { duplicate: true, invoices: [...new Set(exist.map(r => String(r.InvoiceNo)))], months: months };
    }
    let replaced = 0;
    if (exist.length) {
      exist.forEach(r => assertOpen_(ymStr_(r.YM)));
      const ids = new Set(exist.map(r => String(r.ChargeId)));
      replaced = deleteWhere_('Charges', 'ChargeId', v => ids.has(String(v)));
      deleteWhere_('Results', 'ChargeId', v => ids.has(String(v)));
    }

    const stamp = Utilities.formatDate(now, 'Asia/Bangkok', 'yyMMddHHmmss');
    const out = rows.map((r, i) => [
      'C' + stamp + '-' + ('000' + (i + 1)).slice(-4), ym, vendor, r.InvoiceNo || '', r.RefNo || '',
      toDate_(r.Date) || '', norm_(r.Category), String(r.ItemCode || '').trim(), r.Description || '',
      r.Origin || '', r.Dest || '', r.Vehicle || '', num_(r.Qty), norm_(r.Unit), num_(r.ChargedTHB), now, who]);
    appendRows_('Charges', out);
    log_('UPLOAD_CHARGES', ym, vendor + ' ' + out.length + ' lines, replaced ' + replaced);
    return { added: out.length, replaced: replaced };
  } finally { lock.releaseLock(); }
}

/* =========================================================================
 * Verify one month -> rewrites that month in Results
 * ========================================================================= */
function verifyMonth(ym) {
  ym = String(ym || '').slice(0, 7);
  assertOpen_(ym);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const all = readTab_('Charges');
    const charges = all.filter(r => ymStr_(r.YM) === ym).map(r => Object.assign({}, r, { YM: ym }));
    if (!charges.length) throw new Error('No invoice lines for ' + ym);
    // earlier months: raw charge lines + verified lines (item code after mapping)
    const key = r => [norm_(r.Vendor), norm_(r.RefNo), norm_(r.ItemCode), num_(r.Qty), num_(r.ChargedTHB)].join('|');
    const prior = new Set(all.filter(r => ymStr_(r.YM) < ym && norm_(r.RefNo)).map(key)
      .concat(readTab_('Results').filter(r => ymStr_(r.YM) < ym && norm_(r.RefNo)).map(key)));
    const res = verifyCore_(charges, readTab_('Rates'), readTab_('Customs'), cfgFromSettings_(settings_()), prior,
      { itemMap: readTab_('ItemMap'), refAmounts: readTab_('RefAmounts') });

    deleteWhere_('Results', 'YM', v => ymStr_(v) === ym);
    const now = new Date();
    appendRows_('Results', res.map(o => TABS.Results.map(h => h === 'VerifiedAt' ? now : (o[h] === undefined ? '' : o[h]))));
    const sum = summarize_(res, {});
    log_('VERIFY', ym, JSON.stringify(sum.counts));
    return sum;
  } finally { lock.releaseLock(); }
}

/* =========================================================================
 * Screen data
 * ========================================================================= */
function exceptionsByCharge_(ym) {
  const o = {};
  readTab_('Exceptions').filter(r => !ym || ymStr_(r.YM) === ym).forEach(r => {
    const k = String(r.ChargeId);
    (o[k] = o[k] || []).push({ type: String(r.Type), note: String(r.Note || ''), user: r.User,
      time: Utilities.formatDate(new Date(r.Time), 'Asia/Bangkok', 'dd/MM HH:mm') });
  });
  return o;
}

/** Final verdict: an approved EXCEPTION turns a non-OK line into EXCEPT (counted as normal). CAUSE keeps the verdict. */
function finalVerdict_(verdict, exList) {
  if (verdict !== 'OK' && (exList || []).some(e => e.type === 'EXCEPT')) return 'EXCEPT';
  return verdict;
}

/** Error = needs action (HQ: not 정상 / 정상(예외) / 검증제외). */
function isErr_(v) { return ['OK', 'EXCEPT', 'EXCLUDED'].indexOf(v) < 0; }

function summarize_(res, ex) {
  const counts = { OK: 0, OVER: 0, UNDER: 0, UNMATCHED: 0, DUPLICATE: 0, EXCEPT: 0, EXCLUDED: 0, CONFIRMED: 0, WARN: 0 };
  const amt = { charged: 0, expected: 0, over: 0, under: 0, unmatched: 0 };
  const byCat = {}, byInv = {};
  res.forEach(r => {
    const exl = ex[String(r.ChargeId)] || [];
    const v = finalVerdict_(String(r.Verdict), exl);
    counts[v] = (counts[v] || 0) + 1;
    const err = isErr_(v), conf = err && exl.some(e => e.type === 'CAUSE');
    if (conf) counts.CONFIRMED++;
    if (r.Warn) counts.WARN++;
    const ik = String(r.Vendor) + '|' + String(r.InvoiceNo);
    const iv = byInv[ik] = byInv[ik] || { vendor: String(r.Vendor), invoice: String(r.InvoiceNo), lines: 0, charged: 0, over: 0, err: 0, unconfirmed: 0, except: 0 };
    iv.lines++; iv.charged += num_(r.ChargedTHB);
    if (v === 'OVER' || v === 'DUPLICATE') iv.over += num_(r.DiffTHB);
    if (err) { iv.err++; if (!conf) iv.unconfirmed++; }
    if (v === 'EXCEPT') iv.except++;
    const ch = num_(r.ChargedTHB), exp = r.ExpectedTHB === '' ? 0 : num_(r.ExpectedTHB), d = num_(r.DiffTHB);
    amt.charged += ch; amt.expected += exp;
    if (v === 'OVER' || v === 'DUPLICATE') amt.over += d;
    if (v === 'UNDER') amt.under += d;
    if (v === 'UNMATCHED') amt.unmatched += ch;
    const c = String(r.Category) || 'OTHER';
    const b = byCat[c] = byCat[c] || { lines: 0, charged: 0, expected: 0, over: 0, issues: 0 };
    b.lines++; b.charged += ch; b.expected += exp;
    if (v === 'OVER' || v === 'DUPLICATE') b.over += d;
    if (err) b.issues++;
  });
  Object.keys(amt).forEach(k => amt[k] = round2_(amt[k]));
  // Invoice status (HQ BL status): ERROR = unconfirmed errors, CONFIRMED = all errors have a cause tag
  const invoices = Object.keys(byInv).map(k => {
    const i = byInv[k];
    i.charged = round2_(i.charged); i.over = round2_(i.over);
    i.status = i.unconfirmed ? 'ERROR' : i.err ? 'CONFIRMED' : i.except ? 'EXCEPT' : 'OK';
    return i;
  }).sort((a, b) => b.unconfirmed - a.unconfirmed || b.over - a.over);
  return { lines: res.length, counts: counts, amt: amt, byCat: byCat, invoices: invoices };
}

function getAppData(ym) {
  const s = settings_();
  const months = {};
  readTab_('Charges').forEach(r => months[ymStr_(r.YM)] = 1);
  const closed = closedMonths_();
  Object.keys(closed).forEach(m => months[m] = 1);
  const list = Object.keys(months).filter(String).sort().reverse();
  ym = ym || list[0] || Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM');

  const ex = exceptionsByCharge_(ym);
  const res = readTab_('Results').filter(r => ymStr_(r.YM) === ym).map(r => {
    const o = {};
    TABS.Results.forEach(h => o[h] = r[h]);
    o.YM = ym;
    o.Date = r.Date instanceof Date ? Utilities.formatDate(r.Date, 'Asia/Bangkok', 'yyyy-MM-dd') : String(r.Date || '');
    o.VerifiedAt = r.VerifiedAt instanceof Date ? Utilities.formatDate(r.VerifiedAt, 'Asia/Bangkok', 'dd/MM HH:mm') : '';
    o.ex = ex[String(r.ChargeId)] || [];
    o.Final = finalVerdict_(String(r.Verdict), o.ex);
    return o;
  });
  const chargeCount = readTab_('Charges').filter(r => ymStr_(r.YM) === ym).length;
  const vendors = [...new Set(readTab_('Rates').map(r => String(r.Vendor)).filter(String))];
  return {
    version: APP_VERSION, ym: ym, months: list, closed: !!closed[ym], isAdmin: isAdmin_(),
    closeInfo: closed[ym] ? { at: Utilities.formatDate(new Date(closed[ym].ClosedAt), 'Asia/Bangkok', 'dd/MM/yyyy HH:mm'), by: closed[ym].ClosedBy } : null,
    chargeCount: chargeCount, results: res, summary: summarize_(res, ex),
    needVerify: chargeCount !== res.length,
    vendors: vendors.length ? vendors : ['CJ'],
    cfg: cfgFromSettings_(s), cjTo: s.CJ_Email || '', user: user_(),
  };
}

function getRates() {
  const today = new Date(); today.setHours(0, 0, 0, 0);
  const rows = readTab_('Rates').map(r => ({
    RateId: String(r.RateId), Vendor: r.Vendor, Category: norm_(r.Category), ItemCode: norm_(r.ItemCode),
    NameKO: r.NameKO, NameTH: r.NameTH, Origin: r.Origin, Dest: r.Dest, Vehicle: r.Vehicle, Unit: norm_(r.Unit),
    UnitPrice: num_(r.UnitPrice), MinCharge: num_(r.MinCharge), Vat: norm_(r.Vat) === 'Y' ? 'Y' : '',
    ValidFrom: ymd_(toDate_(r.ValidFrom)), ValidTo: ymd_(toDate_(r.ValidTo)), Remark: r.Remark || '',
  }));
  return { rows: rows, issues: rateHealth_(rows, today) };
}

/** Rate table health check: missing price, expired, overlapping periods for the same key. */
function rateHealth_(rows, today) {
  const issues = [];
  const ids = {};
  rows.forEach(r => {
    if (ids[r.RateId]) issues.push({ id: r.RateId, kind: 'DUP_ID' });
    ids[r.RateId] = 1;
    if (!r.UnitPrice) issues.push({ id: r.RateId, kind: 'NO_PRICE' });
    if (r.ValidTo && toDate_(r.ValidTo) < today) issues.push({ id: r.RateId, kind: 'EXPIRED' });
    if (CATEGORIES.indexOf(r.Category) < 0) issues.push({ id: r.RateId, kind: 'BAD_CAT' });
  });
  const key = r => [norm_(r.Vendor), r.ItemCode, norm_(r.Origin), norm_(r.Dest), norm_(r.Vehicle)].join('|');
  const groups = {};
  rows.forEach(r => (groups[key(r)] = groups[key(r)] || []).push(r));
  Object.keys(groups).forEach(k => {
    const g = groups[k];
    for (let i = 0; i < g.length; i++) for (let j = i + 1; j < g.length; j++) {
      const a1 = toDate_(g[i].ValidFrom) || new Date(1900, 0, 1), a2 = toDate_(g[i].ValidTo) || new Date(2999, 0, 1);
      const b1 = toDate_(g[j].ValidFrom) || new Date(1900, 0, 1), b2 = toDate_(g[j].ValidTo) || new Date(2999, 0, 1);
      if (a1 <= b2 && b1 <= a2) issues.push({ id: g[i].RateId + ' / ' + g[j].RateId, kind: 'OVERLAP' });
    }
  });
  return issues;
}

/* =========================================================================
 * Exceptions (type: EXCEPT = accepted as normal, CAUSE = cause confirmed, verdict kept, UNDO)
 * ========================================================================= */
function addException(chargeIds, type, note) {
  if (['EXCEPT', 'CAUSE', 'UNDO'].indexOf(type) < 0) throw new Error('Bad type');
  if (!String(note || '').trim() && type !== 'UNDO') throw new Error('Reason is required');
  const res = {};
  readTab_('Results').forEach(r => res[String(r.ChargeId)] = ymStr_(r.YM));
  const now = new Date(), who = user_();
  const ids = [].concat(chargeIds).map(String).filter(id => res[id]);
  ids.forEach(id => assertOpen_(res[id]));
  if (type === 'UNDO') {
    const set = new Set(ids);
    const n = deleteWhere_('Exceptions', 'ChargeId', v => set.has(String(v)));
    log_('EXCEPTION_UNDO', '', ids.join(',') + ' (' + n + ')');
    return n;
  }
  appendRows_('Exceptions', ids.map(id => [now, who, id, res[id], type, String(note).trim()]));
  log_('EXCEPTION_' + type, '', ids.join(','));
  return ids.length;
}

/* =========================================================================
 * Month close / reopen
 * ========================================================================= */
function closeMonth(ym, note) {
  ym = String(ym).slice(0, 7);
  assertOpen_(ym);
  const d = getAppData(ym);
  if (d.needVerify) throw new Error('Run Verify first (uploaded lines and results differ).');
  const s = d.summary;
  deleteWhere_('MonthClose', 'YM', v => ymStr_(v) === ym);
  appendRows_('MonthClose', [[ym, 'CLOSED', new Date(), user_(), s.lines, s.amt.charged, s.amt.expected,
    s.amt.over, s.amt.under, s.amt.unmatched, note || '']]);
  log_('CLOSE', ym, JSON.stringify(s.counts));
  return true;
}

function reopenMonth(ym) {
  if (!isAdmin_()) throw new Error('Only admins (Settings: AdminEmails) can reopen a month.');
  ym = String(ym).slice(0, 7);
  const sh = sheet_('MonthClose');
  readTab_('MonthClose').forEach(r => { if (ymStr_(r.YM) === ym) sh.getRange(r._row, 2).setValue('REOPENED'); });
  log_('REOPEN', ym, '');
  return true;
}

/* =========================================================================
 * Correction request to CJ — Gmail DRAFT only, never send (Thai)
 * ========================================================================= */
function buildCorrectionMail(ym, vendor) {
  const d = getAppData(ym);
  const lines = d.results.filter(r => (r.Final === 'OVER' || r.Final === 'DUPLICATE') && norm_(r.Vendor) === norm_(vendor));
  if (!lines.length) throw new Error('No OVER / DUPLICATE lines for ' + vendor + ' in ' + ym);
  const fmt = n => Number(n || 0).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  let total = 0;
  const body = lines.map((r, i) => {
    total += num_(r.DiffTHB);
    return (i + 1) + '. Invoice ' + r.InvoiceNo + ' / Ref ' + (r.RefNo || '-') + ' / ' + r.ItemCode
      + (r.Description ? ' (' + r.Description + ')' : '') + '\n'
      + '   เรียกเก็บ ' + fmt(r.ChargedTHB) + ' บาท | ตามสัญญา ' + fmt(r.ExpectedTHB) + ' บาท | ส่วนต่าง +' + fmt(r.DiffTHB) + ' บาท'
      + (r.Final === 'DUPLICATE' ? ' (เรียกเก็บซ้ำ)' : '');
  }).join('\n');
  const subject = '[Coway Thailand] ขอให้ตรวจสอบและแก้ไขใบแจ้งหนี้ค่าขนส่ง/คลังสินค้า เดือน ' + ym;
  const text = 'เรียน ทีม ' + vendor + '\n\n'
    + 'จากการตรวจสอบใบแจ้งหนี้เดือน ' + ym + ' เทียบกับอัตราตามสัญญา พบรายการที่ต้องการให้ตรวจสอบ ' + lines.length + ' รายการ ดังนี้\n\n'
    + body + '\n\n'
    + 'รวมส่วนต่าง ' + fmt(total) + ' บาท\n\n'
    + 'รบกวนตรวจสอบและส่งใบแจ้งหนี้ฉบับแก้ไข (หรือใบลดหนี้) หรือแจ้งเหตุผลประกอบ หากรายการใดถูกต้องแล้ว\n\n'
    + 'ขอบคุณครับ/ค่ะ\nทีม LC — Coway Thailand';
  return { to: d.cjTo, subject: subject, body: text, count: lines.length, total: round2_(total) };
}

function createCorrectionDraft(ym, vendor) {
  const m = buildCorrectionMail(ym, vendor);
  if (!m.to) throw new Error('Fill CJ_Email in Settings first.');
  const opt = {};
  const cc = settings_().CC_Email;
  if (cc) opt.cc = cc;
  const dr = GmailApp.createDraft(m.to, m.subject, m.body, opt);
  log_('DRAFT_MAIL', ym, vendor + ' ' + m.count + ' lines ' + m.total);
  return dr.getId();
}

/* =========================================================================
 * setup(): run once from the editor. Creates tabs + SAMPLE data (safe to re-run).
 * SAMPLE rates/prices are made up — replace with the real CJ contract before use.
 * ========================================================================= */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());
  const d = s => toDate_(s);
  const sample = {
    Settings: [
      ['TolerancePct', 0, 'HQ rule: ±0% — contract amount must match exactly'],
      ['ToleranceTHB', 1, 'Rounding allowance in THB'],
      ['ServiceVatPct', 7, 'Thai VAT % — applied to rates with Vat = Y'],
      ['CJ_Email', '', 'CJ billing contact (correction mail drafts)'],
      ['CC_Email', '', 'CC for all drafts'],
      ['AdminEmails', '', 'Who can reopen a closed month (comma separated). Blank = everyone'],
    ],
    Rates: [
      ['SAMPLE-T01', 'CJ', 'TRANSPORT', 'TRUCK', 'CDC→DSC 4W(1.5톤)', 'ขนส่ง CDC→DSC รถ 4 ล้อ', 'CDC', 'DSC-BKK1', '4W', 'TRIP', 1800, 0, 'N', '2026-01-01', '2026-12-31', 'SAMPLE price'],
      ['SAMPLE-T02', 'CJ', 'TRANSPORT', 'TRUCK', 'CDC→DSC 6W(5톤)', 'ขนส่ง CDC→DSC รถ 6 ล้อ', 'CDC', 'DSC-BKK1', '6W', 'TRIP', 3200, 0, 'N', '2026-01-01', '2026-12-31', 'SAMPLE price'],
      ['SAMPLE-T03', 'CJ', 'TRANSPORT', 'TRUCK', 'CDC→DSC 4W(1.5톤) 공통', 'ขนส่ง รถ 4 ล้อ (ทั่วไป)', 'CDC', '', '4W', 'TRIP', 2200, 0, 'N', '2026-01-01', '2026-12-31', 'SAMPLE: common rate, any destination'],
      ['SAMPLE-S01', 'CJ', 'STORAGE', 'STORAGE', '보관료 (팔레트·월)', 'ค่าเก็บรักษา (พาเลท/เดือน)', '', '', '', 'PLT_MONTH', 350, 0, 'N', '2026-01-01', '2026-12-31', 'SAMPLE: avg pallets (15th & month end)'],
      ['SAMPLE-H01', 'CJ', 'HANDLING', 'HANDLING_IN', '입고 하역', 'ค่าขนถ่ายขาเข้า', '', '', '', 'PLT', 60, 0, 'N', '2026-01-01', '2026-12-31', 'SAMPLE price'],
      ['SAMPLE-H02', 'CJ', 'HANDLING', 'HANDLING_OUT', '출고 하역', 'ค่าขนถ่ายขาออก', '', '', '', 'PLT', 60, 300, 'N', '2026-01-01', '2026-12-31', 'SAMPLE: min charge 300'],
      ['SAMPLE-C01', 'CJ', 'OTHER', 'CUSTOMS_FEE', '통관 수수료 (건당 고정)', 'ค่าดำเนินพิธีการศุลกากร (ต่อใบขน)', '', '', '', 'FIXED', 1500, 0, 'Y', '2026-01-01', '2026-12-31', 'SAMPLE: fixed per declaration, VAT 7%'],
    ],
    ItemMap: [
      ['CJ', 'Transportation*', 'TRUCK', 'MAP', 'SAMPLE: CJ wording -> standard code'],
      ['CJ', 'Customs clearance fee', 'CUSTOMS_FEE', 'MAP', 'SAMPLE'],
      ['', 'OTHER CHARGE', '', 'EXCLUDE', 'Actual-cost / one-off item — no fixed rate (HQ 검증제외)'],
    ],
    RefAmounts: [
      ['STO-1004', 'TRUCK', 2500, 'N', 'SAMPLE: special trip agreed by mail'],
    ],
    Customs: [
      ['A001-1-2612-00001', 'BL-SAMPLE-01', d('2026-12-03'), 12000, 25340, 0, new Date(), 'setup'],
    ],
    Charges: [
      ['SAMPLE-1', '2026-12', 'CJ', 'INV-S-001', 'STO-1001', d('2026-12-05'), 'TRANSPORT', 'TRUCK', 'CDC to BKK1', 'CDC', 'DSC-BKK1', '4W', 1, 'TRIP', 1800, new Date(), 'setup'],
      ['SAMPLE-2', '2026-12', 'CJ', 'INV-S-001', 'STO-1002', d('2026-12-06'), 'TRANSPORT', 'TRUCK', 'CDC to BKK1', 'CDC', 'DSC-BKK1', '6W', 1, 'TRIP', 3500, new Date(), 'setup'],
      ['SAMPLE-3', '2026-12', 'CJ', 'INV-S-001', 'STO-1002', d('2026-12-06'), 'TRANSPORT', 'TRUCK', 'CDC to BKK1', 'CDC', 'DSC-BKK1', '6W', 1, 'TRIP', 3500, new Date(), 'setup'],
      ['SAMPLE-4', '2026-12', 'CJ', 'INV-S-002', 'STOR-2612', d('2026-12-31'), 'STORAGE', 'STORAGE', 'Storage Dec', '', '', '', 7300, 'PLT_MONTH', 2555000, new Date(), 'setup'],
      ['SAMPLE-5', '2026-12', 'CJ', 'INV-S-002', 'OUT-2612', d('2026-12-31'), 'HANDLING', 'HANDLING_OUT', 'Outbound', '', '', '', 3, 'PLT', 300, new Date(), 'setup'],
      ['SAMPLE-6', '2026-12', 'CJ', 'INV-S-003', 'A001-1-2612-00001', d('2026-12-03'), 'DUTY_VAT', 'DUTY_VAT', 'Duty+VAT advance', '', '', '', 1, '', 37340, new Date(), 'setup'],
      ['SAMPLE-7', '2026-12', 'CJ', 'INV-S-001', 'STO-1003', d('2026-12-07'), 'TRANSPORT', 'TRUCK', 'CDC to Chiang Mai', 'CDC', 'DSC-CNX', '6W', 1, 'TRIP', 9000, new Date(), 'setup'],
      ['SAMPLE-8', '2026-12', 'CJ', 'INV-S-003', 'A001-1-2612-00001', d('2026-12-03'), '', 'Customs clearance fee', '', '', '', '', 1, '', 1605, new Date(), 'setup'],
      ['SAMPLE-9', '2026-12', 'CJ', 'INV-S-003', 'A001-1-2612-00001', d('2026-12-03'), '', 'OTHER CHARGE', 'Overtime', '', '', '', 1, '', 800, new Date(), 'setup'],
      ['SAMPLE-10', '2026-12', 'CJ', 'INV-S-001', 'STO-1004', d('2026-12-08'), 'TRANSPORT', 'Transportation 4W', '', 'CDC', 'DSC-BKK1', '4W', 1, 'TRIP', 2500, new Date(), 'setup'],
      ['SAMPLE-11', '2026-12', 'CJ', 'INV-S-001', 'STO-1005', d('2026-12-09'), 'TRANSPORT', 'TRUCK', 'CDC to Rayong', 'CDC', 'DSC-RYG', '4W', 1, 'TRIP', 2200, new Date(), 'setup'],
    ],
    Results: [], Exceptions: [], MonthClose: [], Log: [],
  };
  Object.keys(TABS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (sh) return;                                   // never overwrite an existing tab
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, TABS[name].length).setValues([TABS[name]]).setFontWeight('bold').setBackground('#F5F5F7');
    sh.setFrozenRows(1);
    const rows = sample[name] || [];
    if (rows.length) sh.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  });
  const first = ss.getSheetByName('Sheet1') || ss.getSheetByName('ชีต1') || ss.getSheetByName('시트1');
  if (first && ss.getSheets().length > 1 && first.getLastRow() === 0) ss.deleteSheet(first);
  return 'OK — tabs created. Replace SAMPLE rows in Rates / Charges / Customs with real data.';
}

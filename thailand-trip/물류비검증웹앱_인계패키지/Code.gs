/**
 * Logistics Cost Verification Web App — Coway Thailand LC Team   (v0.2)
 * ---------------------------------------------------------------------------
 * Same rules as HQ "Export Freight Verification" (freight.gl.scm.coway.do),
 * rebuilt for Thailand IMPORT + domestic invoices:
 *   - Forwarders (Sintop/Hansol, LX Pantos, Eastern Air …): ocean freight (USD), THC, D/O, cleaning, handling …
 *   - CJ: customs clearance, trucking port -> CDC, gate / lift charges, unstuffing, storage, CDC -> DSC trucking
 *   - Duty / VAT advances vs the import declaration
 * Each invoice line is compared with the contract tariff (Rates tab), one B/L at a time.
 *
 * HQ rules kept:
 *  - THB tolerance ±0% (rounding 1 THB) · USD rates compared in USD within ±0.5% (exchange-rate rounding)
 *  - Units: per container (20GP/40GP/40HC) · per B/L (B/L, SHP, SET) · per trip · fixed
 *  - Amounts compared BEFORE VAT; VAT 7% column checked separately (rate Vat = Y)
 *  - Invoice wording -> standard item (ItemMap) · "verification excluded" items (insurance, one-off)
 *  - "As per receipt" lines = pass-through, check the attached official receipt (not a tariff)
 *  - Per-shipment confirmed amounts · common-rate fallback + duplicate-rate warnings
 *  - Duplicate billing (same month or earlier) · same B/L + item billed by two vendors
 *  - Exception / cause tag · month close
 *
 *   Upload invoice  ->  Verify  ->  OK / OVER / UNDER / UNMATCHED / DUPLICATE / EXCLUDED
 *   ->  Exception / cause tag  ->  Month close  ->  Correction mail DRAFT (CJ: Thai · forwarders: English)
 *
 * Container-bound Apps Script: create it from the Google Sheet
 * (Extensions > Apps Script), paste Code.gs + Index.html + appsscript.json.
 * First run (from the editor):  setup()   -> creates all tabs with SAMPLE data
 * Deploy:                       Deploy > New deployment > Web app
 *
 * Rules (do not change without LC Manager approval):
 *  - Mails are NEVER sent automatically. The app only creates Gmail DRAFTS.
 *  - Contract rates, tolerance and all master data live in the sheet tabs, not in the code.
 *  - A closed month cannot be uploaded / verified again until an admin reopens it.
 */

const APP_VERSION = 'v0.2';

// Sheet tab names and headers (row 1). Change headers only together with the code.
const TABS = {
  Settings:   ['Key', 'Value', 'Note'],
  Rates:      ['RateId', 'Vendor', 'Category', 'ItemCode', 'NameKO', 'NameTH', 'Origin', 'Dest', 'Vehicle',
               'Unit', 'Currency', 'UnitPrice', 'MinCharge', 'Vat', 'ValidFrom', 'ValidTo', 'Remark'],
  ItemMap:    ['Vendor', 'InvoiceText', 'ItemCode', 'Action', 'Note'],
  RefAmounts: ['RefNo', 'ItemCode', 'AmountTHB', 'Vat', 'Note'],
  Charges:    ['ChargeId', 'YM', 'Vendor', 'InvoiceNo', 'RefNo', 'Date', 'Category', 'ItemCode', 'Description',
               'Origin', 'Dest', 'Vehicle', 'Qty', 'Unit', 'Currency', 'AmountCur', 'ExRate', 'ChargedTHB', 'VatTHB',
               'ChargeType', 'UploadedAt', 'UploadedBy'],
  Customs:    ['DeclNo', 'BL', 'DeclDate', 'DutyTHB', 'VatTHB', 'OtherTHB', 'UploadedAt', 'UploadedBy'],
  Results:    ['ChargeId', 'YM', 'Vendor', 'InvoiceNo', 'RefNo', 'Date', 'Category', 'ItemCode', 'Description',
               'Qty', 'Unit', 'Currency', 'ChargedTHB', 'ExpectedTHB', 'DiffTHB', 'DiffPct', 'Verdict', 'Reason',
               'RateId', 'Basis', 'Warn', 'VerifiedAt'],
  Exceptions: ['Time', 'User', 'ChargeId', 'YM', 'Type', 'Note'],
  MonthClose: ['YM', 'Status', 'ClosedAt', 'ClosedBy', 'Lines', 'ChargedTHB', 'ExpectedTHB', 'OverTHB',
               'UnderTHB', 'UnmatchedTHB', 'Note'],
  Log:        ['Time', 'User', 'Action', 'YM', 'Detail'],
};

const CATEGORIES = ['TRANSPORT', 'PORT', 'CUSTOMS', 'STORAGE', 'HANDLING', 'DUTY_VAT', 'OTHER'];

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

/** Container / vehicle type: 40HQ = 40HC, 40' = 40GP, 40'HC = 40HC, 4W / 6W kept. */
function equip_(s) {
  const k = norm_(s).replace(/['’`]/g, '');
  const m = k.match(/(20|40|45)(GP|DV|DC|HC|HQ|RF|FT)?/);
  if (!m) return k;
  const t = !m[2] || m[2] === 'DV' || m[2] === 'DC' || m[2] === 'FT' ? 'GP' : m[2] === 'HQ' ? 'HC' : m[2];
  return m[1] + t;
}

/** Billing unit: per container (CNTR) · per B/L or shipment (BL) · per trip · others as written. */
function unit_(u) {
  const k = norm_(u).replace(/[\/.]/g, '');
  if (!k || k === '-') return '';
  if (['BL', 'SHP', 'SHPT', 'SHIPMENT', 'JOB', 'DOC', 'SET', 'HBL'].indexOf(k) >= 0) return 'BL';
  if (['CONT', 'CTR', 'CNTR', 'CONTAINER', 'TEU', 'FCL'].indexOf(k) >= 0 || /^(CONTAINER)?(20|40|45)/.test(k)) return 'CNTR';
  if (['TRIP', 'TRUCK', 'TRIPS'].indexOf(k) >= 0) return 'TRIP';
  return k;
}

/**
 * Core verification. Pure function: same input -> same output (audit-safe).
 *  charges   : rows of the Charges tab (objects)
 *  rates     : rows of the Rates tab
 *  customs   : rows of the Customs tab
 *  cfg       : { tolPct, tolThb, usdTolPct, vatPct }
 *  priorKeys : Set of duplicate keys already billed in OTHER months (optional)
 *  maps      : { itemMap: ItemMap rows, refAmounts: RefAmounts rows } (optional)
 *
 * Order (same as HQ):  item-name mapping -> excluded / as-per-receipt -> duplicate -> per-shipment confirmed
 *                      amount -> duty/VAT vs customs -> contract rate (specific first, common-rate fallback)
 *  - Amounts are compared BEFORE VAT (Thai invoices show VAT in a separate column); VAT 7% is checked separately.
 *  - USD rates are compared in USD (HQ: "USD 기준 일치 ≤ 0.5% — 환율 환산차로 정상").
 */
function verifyCore_(charges, rates, customs, cfg, priorKeys, maps) {
  const tolPct = Number(cfg.tolPct) || 0, tolThb = Number(cfg.tolThb) || 0;
  const usdTol = cfg.usdTolPct === undefined ? 0.5 : Number(cfg.usdTolPct) || 0;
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
    refAmt[norm_(a.RefNo) + '|' + norm_(a.ItemCode)] = { amt: num_(a.AmountTHB), note: String(a.Note || '') };
  });

  const decl = {};
  customs.forEach(c => {
    const rec = { duty: num_(c.DutyTHB), vat: num_(c.VatTHB), other: num_(c.OtherTHB), no: c.DeclNo, bl: c.BL };
    if (norm_(c.DeclNo)) decl[norm_(c.DeclNo)] = rec;
    if (norm_(c.BL)) decl[norm_(c.BL)] = rec;
  });

  const R = rates.map((r, i) => ({
    row: i, id: String(r.RateId), vendor: norm_(r.Vendor), cat: norm_(r.Category), item: norm_(r.ItemCode),
    origin: norm_(r.Origin), dest: norm_(r.Dest), veh: r.Vehicle === '' || r.Vehicle == null ? '' : equip_(r.Vehicle),
    unit: unit_(r.Unit), cur: norm_(r.Currency) || 'THB',
    priceRaw: r.UnitPrice, price: num_(r.UnitPrice), min: num_(r.MinCharge), vat: yes(r.Vat),
    from: toDate_(r.ValidFrom), to: toDate_(r.ValidTo),
  }));

  // same B/L + item billed by two different vendors (HQ cross check)
  const vendorsByRefItem = {};

  const seen = {};
  const results = charges.map(c => {
    const cv = norm_(c.Vendor);
    const rawUnit = norm_(c.Unit);
    const out = {
      ChargeId: c.ChargeId, YM: c.YM, Vendor: c.Vendor, InvoiceNo: c.InvoiceNo, RefNo: c.RefNo,
      Date: ymd_(toDate_(c.Date)), Category: norm_(c.Category), ItemCode: norm_(c.ItemCode),
      Description: c.Description || '', Qty: num_(c.Qty) || 1, Unit: unit_(c.Unit), Currency: norm_(c.Currency) || 'THB',
      ChargedTHB: num_(c.ChargedTHB),
      ExpectedTHB: '', DiffTHB: '', DiffPct: '', Verdict: 'UNMATCHED', Reason: '', RateId: '', Basis: '', Warn: '',
    };
    const equip = equip_(c.Vehicle) || (out.Unit === 'CNTR' && /\d/.test(rawUnit) ? equip_(rawUnit) : '');
    const warn = [];
    let mapNote = '';
    const fin = () => { out.Warn = warn.join(' | '); if (mapNote) out.Basis = mapNote + ' · ' + out.Basis; return out; };

    // VAT check (separate column on Thai invoices)
    const vatTHB = c.VatTHB === '' || c.VatTHB == null ? null : num_(c.VatTHB);

    // 0) Item-name mapping / excluded items / as-per-receipt
    const knownCode = R.some(r => r.item === out.ItemCode);
    const mp = (!knownCode && mapItem(cv, c.ItemCode)) || (!knownCode && mapItem(cv, c.Description)) || mapItem(cv, c.ItemCode);
    if (mp && mp.action === 'EXCLUDE') {
      out.Verdict = 'EXCLUDED'; out.Reason = 'EXCLUDE_ITEM';
      out.Basis = '"' + (c.ItemCode || c.Description) + '" = actual-cost / one-off item, no fixed rate' + (mp.note ? ' (' + mp.note + ')' : '');
      return fin();
    }
    if (mp && mp.code && mp.code !== out.ItemCode) {
      mapNote = '"' + (c.ItemCode || c.Description) + '" mapped to ' + mp.code;
      out.ItemCode = mp.code;
    }
    if (/RECEIPT/.test(norm_(c.ChargeType)) || (mp && mp.action === 'RECEIPT')) {
      out.Verdict = 'EXCLUDED'; out.Reason = 'RECEIPT';
      out.Basis = 'As per receipt — check the attached official receipt (customs / port)';
      return fin();
    }
    if (!out.Category) {
      const r0 = R.find(r => r.item === out.ItemCode);
      out.Category = r0 ? r0.cat : 'OTHER';
    }
    if (norm_(c.RefNo)) {
      const k = norm_(c.RefNo) + '|' + out.ItemCode;
      (vendorsByRefItem[k] = vendorsByRefItem[k] || new Set()).add(cv);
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
      out.RateId = 'REF:' + c.RefNo;
      out.Basis = 'Confirmed amount for ' + c.RefNo + ' = ' + ra.amt + (ra.note ? ' (' + ra.note + ')' : '');
      return fin(judge_(out, ra.amt, out.ChargedTHB, tolPct, tolThb));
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
    const co = norm_(c.Origin), cd = norm_(c.Dest);
    const byItem = R.filter(r => r.item === out.ItemCode && (!r.vendor || r.vendor === cv));
    if (!byItem.length) { out.Reason = 'NO_ITEM'; out.Basis = 'Item code "' + out.ItemCode + '" not in Rates'; return fin(); }
    const inPeriod = byItem.filter(r => (!r.from || !date || r.from <= date) && (!r.to || !date || r.to >= date));
    if (!inPeriod.length) { out.Reason = 'NO_PERIOD'; out.Basis = 'No rate valid on ' + out.Date; return fin(); }
    const onRoute = inPeriod.filter(r => (!r.origin || r.origin === co) && (!r.dest || r.dest === cd) && (!r.veh || r.veh === equip));
    if (!onRoute.length) {
      const needRoute = inPeriod.some(r => r.origin || r.dest) && !co && !cd;
      out.Reason = needRoute ? 'NO_ROUTE_INFO' : 'NO_ROUTE';
      out.Basis = needRoute ? 'Invoice has no origin/destination — cannot match a route rate (upload the detail sheet)'
        : 'No rate for ' + [co || '-', cd || '-', equip || '-'].join(' / ') + ' (origin/dest/container·vehicle)';
      return fin();
    }
    const score = r => (r.vendor ? 1 : 0) + (r.origin ? 1 : 0) + (r.dest ? 1 : 0) + (r.veh ? 1 : 0);
    onRoute.sort((a, b) => score(b) - score(a) || ((b.from || 0) - (a.from || 0)) || (b.row - a.row));
    const best = onRoute[0];
    const same = r => score(r) === score(best) && +(r.from || 0) === +(best.from || 0) && r.vendor === best.vendor
      && r.origin === best.origin && r.dest === best.dest && r.veh === best.veh;
    if (onRoute.length > 1 && same(onRoute[1])) warn.push('Duplicate rate rows for the same condition — last row ' + best.id + ' used, clean up Rates');
    ['origin', 'dest', 'veh'].forEach(f => {
      if (!best[f] && inPeriod.some(r => r[f])) warn.push('No ' + (f === 'veh' ? 'container/vehicle' : f) + '-specific rate matched — common rate ' + best.id + ' used');
    });
    out.RateId = best.id;
    if (best.priceRaw === '' || best.priceRaw == null) {
      out.Verdict = 'EXCLUDED'; out.Reason = 'NO_PRICE';
      out.Basis = best.id + ' has no unit price';
      return fin();
    }
    if (out.Unit && best.unit && best.unit !== 'FIXED' && out.Unit !== best.unit) {
      out.Reason = 'UNIT';
      out.Basis = 'Unit ' + out.Unit + ' ≠ contract unit ' + best.unit;
      return fin();
    }
    const qty = best.unit === 'FIXED' ? 1 : out.Qty;
    const qtyTxt = best.unit === 'FIXED' ? 'fixed per Ref' : best.unit === 'CNTR' ? (best.veh || equip || 'CNTR') + '×' + out.Qty
      : best.unit === 'BL' ? 'per B/L ×' + out.Qty : out.Qty + (best.unit ? ' ' + best.unit : '');

    // VAT column check
    if (vatTHB !== null) {
      const expVat = round2_(out.ChargedTHB * vatPct / 100);
      if (best.vat && Math.abs(vatTHB - expVat) > 1) warn.push('VAT ' + vatTHB + ' ≠ ' + vatPct + '% of ' + out.ChargedTHB + ' (' + expVat + ')');
      if (!best.vat && vatTHB > 0) warn.push('VAT ' + vatTHB + ' charged on a non-VAT item');
    }

    // Foreign-currency rate: compare in that currency (HQ rule)
    if (best.cur !== 'THB') {
      const ex = num_(c.ExRate);
      const chargedCur = c.AmountCur !== '' && c.AmountCur != null ? num_(c.AmountCur)
        : (out.Currency === best.cur && ex ? out.ChargedTHB / ex : null);
      if (chargedCur === null) {
        out.Reason = 'NO_FX';
        out.Basis = best.id + ' is in ' + best.cur + ' but the invoice line has no ' + best.cur + ' amount / exchange rate';
        return fin();
      }
      const expCur = Math.max(best.price * qty, best.min || 0);
      const dCur = round2_(chargedCur - expCur), pct = expCur ? Math.abs(dCur) / expCur * 100 : 0;
      out.ExpectedTHB = ex ? round2_(expCur * ex) : '';
      out.DiffTHB = ex ? round2_(out.ChargedTHB - expCur * ex) : '';
      out.DiffPct = expCur ? round2_(dCur / expCur * 100) : '';
      out.Verdict = pct <= usdTol ? 'OK' : dCur > 0 ? 'OVER' : 'UNDER';
      out.Reason = out.Verdict === 'OK' ? '' : 'DIFF';
      if (ex && Math.abs(out.ChargedTHB - chargedCur * ex) > 1) warn.push('THB ' + out.ChargedTHB + ' ≠ ' + chargedCur + ' ' + best.cur + ' × ' + ex);
      out.Basis = best.id + ': ' + best.price + ' ' + best.cur + ' × ' + qtyTxt + ' = ' + round2_(expCur) + ' ' + best.cur
        + ' vs charged ' + round2_(chargedCur) + ' ' + best.cur + (ex ? ' (ex.rate ' + ex + ')' : '')
        + ' = diff ' + dCur + ' ' + best.cur + ' (' + out.DiffPct + '%, tolerance ±' + usdTol + '%)';
      return fin();
    }

    const exp = Math.max(best.price * qty, best.min || 0);
    out.Basis = best.id + ': ' + best.price + ' THB × ' + qtyTxt
      + (best.min && best.price * qty < best.min ? ' (min charge ' + best.min + ')' : '')
      + (best.vat ? ' · +VAT ' + vatPct + '%' : ' · no VAT') + ' = ' + round2_(exp) + ' (before VAT)';
    return fin(judge_(out, exp, out.ChargedTHB, tolPct, tolThb));
  });

  results.forEach(o => {
    const s = vendorsByRefItem[norm_(o.RefNo) + '|' + o.ItemCode];
    if (s && s.size > 1 && o.Verdict !== 'EXCLUDED') o.Warn = (o.Warn ? o.Warn + ' | ' : '') + 'Same B/L + item billed by ' + [...s].join(' & ');
  });
  return results;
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
  return { tolPct: n(s.TolerancePct, 0), tolThb: n(s.ToleranceTHB, 1), usdTolPct: n(s.UsdTolerancePct, 0.5), vatPct: n(s.ServiceVatPct, 7) };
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
    const vendor = String(payload.vendor || '').trim().toUpperCase() || 'CJ';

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
      r.Origin || '', r.Dest || '', r.Vehicle || '', num_(r.Qty) || 1, String(r.Unit || '').trim(), norm_(r.Currency) || 'THB',
      blankOr_(r.AmountCur), blankOr_(r.ExRate), chargedTHB_(r), blankOr_(r.VatTHB), String(r.ChargeType || '').trim(), now, who]);
    appendRows_('Charges', out);
    log_('UPLOAD_CHARGES', ym, vendor + ' ' + out.length + ' lines, replaced ' + replaced);
    return { added: out.length, replaced: replaced };
  } finally { lock.releaseLock(); }
}

function blankOr_(v) { return v === '' || v == null ? '' : num_(v); }

/** THB amount BEFORE VAT. Invoice may give it directly (Amount / Sub Amt / Billing Amount),
 *  or only the foreign amount × ex.rate, or only rate × qty (× ex.rate). */
function chargedTHB_(r) {
  if (r.ChargedTHB !== '' && r.ChargedTHB != null) return num_(r.ChargedTHB);
  const ex = r.ExRate === '' || r.ExRate == null ? 1 : num_(r.ExRate) || 1;
  if (r.AmountCur !== '' && r.AmountCur != null) return round2_(num_(r.AmountCur) * ex);
  if (r.Rate !== '' && r.Rate != null) return round2_(num_(r.Rate) * (num_(r.Qty) || 1) * ex);
  return 0;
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
    // Excluded (receipt / actual cost) and approved exceptions are accepted as billed
    const ch = num_(r.ChargedTHB), d = num_(r.DiffTHB);
    const exp = v === 'EXCLUDED' || v === 'EXCEPT' ? ch : r.ExpectedTHB === '' ? 0 : num_(r.ExpectedTHB);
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
  const vendors = [...new Set(readTab_('Rates').concat(readTab_('Charges'))
    .map(r => String(r.Vendor || '').trim().toUpperCase()).filter(String))].sort();
  return {
    version: APP_VERSION, ym: ym, months: list, closed: !!closed[ym], isAdmin: isAdmin_(),
    closeInfo: closed[ym] ? { at: Utilities.formatDate(new Date(closed[ym].ClosedAt), 'Asia/Bangkok', 'dd/MM/yyyy HH:mm'), by: closed[ym].ClosedBy } : null,
    chargeCount: chargeCount, results: res, summary: summarize_(res, ex),
    needVerify: chargeCount !== res.length,
    vendors: vendors.length ? vendors : ['CJ'],
    cfg: cfgFromSettings_(s), user: user_(),
  };
}

function getRates() {
  const today = new Date(); today.setHours(0, 0, 0, 0);
  const rows = readTab_('Rates').map(r => ({
    RateId: String(r.RateId), Vendor: r.Vendor, Category: norm_(r.Category), ItemCode: norm_(r.ItemCode),
    NameKO: r.NameKO, NameTH: r.NameTH, Origin: r.Origin, Dest: r.Dest, Vehicle: r.Vehicle, Unit: norm_(r.Unit), Currency: norm_(r.Currency) || 'THB',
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
/** CJ / DSC -> Thai mail. Other vendors (forwarders) -> English mail. Draft only, never sent. */
function buildCorrectionMail(ym, vendor) {
  const d = getAppData(ym);
  const lines = d.results.filter(r => (r.Final === 'OVER' || r.Final === 'DUPLICATE') && norm_(r.Vendor) === norm_(vendor));
  if (!lines.length) throw new Error('No OVER / DUPLICATE lines for ' + vendor + ' in ' + ym);
  const th = ['CJ', 'DSC'].indexOf(norm_(vendor)) >= 0;
  const fmt = n => Number(n || 0).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  let total = 0;
  const body = lines.map((r, i) => {
    total += num_(r.DiffTHB);
    const head = (i + 1) + '. Invoice ' + r.InvoiceNo + ' / B/L·Ref ' + (r.RefNo || '-') + ' / ' + r.ItemCode
      + (r.Description ? ' (' + r.Description + ')' : '') + '\n   ';
    return head + (th
      ? 'เรียกเก็บ ' + fmt(r.ChargedTHB) + ' บาท | ตามสัญญา ' + fmt(r.ExpectedTHB) + ' บาท | ส่วนต่าง +' + fmt(r.DiffTHB) + ' บาท'
        + (r.Final === 'DUPLICATE' ? ' (เรียกเก็บซ้ำ)' : '')
      : 'Charged ' + fmt(r.ChargedTHB) + ' THB | Contract ' + fmt(r.ExpectedTHB) + ' THB | Difference +' + fmt(r.DiffTHB) + ' THB'
        + (r.Final === 'DUPLICATE' ? ' (duplicate billing)' : ''));
  }).join('\n');
  const subject = th
    ? '[Coway Thailand] ขอให้ตรวจสอบและแก้ไขใบแจ้งหนี้ เดือน ' + ym
    : '[Coway Thailand] Request to review invoices — ' + ym;
  const text = th
    ? 'เรียน ทีม ' + vendor + '\n\n'
      + 'จากการตรวจสอบใบแจ้งหนี้เดือน ' + ym + ' เทียบกับอัตราตามสัญญา พบรายการที่ต้องการให้ตรวจสอบ ' + lines.length + ' รายการ ดังนี้\n\n'
      + body + '\n\n' + 'รวมส่วนต่าง ' + fmt(total) + ' บาท\n\n'
      + 'รบกวนตรวจสอบและส่งใบแจ้งหนี้ฉบับแก้ไข (หรือใบลดหนี้) หรือแจ้งเหตุผลประกอบ หากรายการใดถูกต้องแล้ว\n\n'
      + 'ขอบคุณครับ/ค่ะ\nทีม LC — Coway Thailand'
    : 'Dear ' + vendor + ' team,\n\n'
      + 'We checked your invoices for ' + ym + ' against the agreed tariff and found ' + lines.length + ' line(s) to review:\n\n'
      + body + '\n\n' + 'Total difference: ' + fmt(total) + ' THB\n\n'
      + 'Please send a revised invoice (or credit note), or let us know the reason if a line is correct.\n\n'
      + 'Best regards,\nLC team — Coway Thailand';
  const st = settings_();
  const to = st['Email_' + String(vendor).trim().toUpperCase()] || st.DefaultVendorEmail || '';
  return { to: to, subject: subject, body: text, count: lines.length, total: round2_(total), lang: th ? 'th' : 'en' };
}

function createCorrectionDraft(ym, vendor) {
  const m = buildCorrectionMail(ym, vendor);
  if (!m.to) throw new Error('Fill Email_' + String(vendor).trim().toUpperCase() + ' (or DefaultVendorEmail) in Settings first.');
  const opt = {};
  const cc = settings_().CC_Email;
  if (cc) opt.cc = cc;
  const dr = GmailApp.createDraft(m.to, m.subject, m.body, opt);
  log_('DRAFT_MAIL', ym, vendor + ' ' + m.count + ' lines ' + m.total);
  return dr.getId();
}

/* =========================================================================
 * setup(): run once from the editor. Creates tabs + SAMPLE data (safe to re-run).
 * SAMPLE rates = prices seen on Nov–Dec 2026 invoices, NOT the contract — replace with the signed tariffs.
 * ========================================================================= */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());
  const d = s => toDate_(s);
  const sample = {
    // SAMPLE data is taken from real Nov–Dec 2026 invoices (Sintop · LX Pantos · CJ).
    // SAMPLE rates = the December invoice prices, NOT the contract. Replace with the signed tariff before use.
    Settings: [
      ['TolerancePct', 0, 'HQ rule: ±0% — THB contract amount must match exactly'],
      ['ToleranceTHB', 1, 'Rounding allowance in THB'],
      ['UsdTolerancePct', 0.5, 'HQ rule: USD rates are compared in USD, within ±0.5% (exchange-rate rounding)'],
      ['ServiceVatPct', 7, 'Thai VAT % — checked on rates with Vat = Y'],
      ['Email_SINTOP', '', 'Correction mail drafts: one key per vendor, Email_<VENDOR>'],
      ['Email_CJ', '', ''],
      ['Email_LX PANTOS', '', ''],
      ['DefaultVendorEmail', '', 'Used when there is no Email_<VENDOR> key'],
      ['CC_Email', '', 'CC for all drafts'],
      ['AdminEmails', '', 'Who can reopen a closed month (comma separated). Blank = everyone'],
    ],
    Rates: [
      ['S-SIN-OF', 'SINTOP', 'TRANSPORT', 'OCEAN_FREIGHT', '해상운임 부산→램차방', 'ค่าระวางเรือ ปูซาน→แหลมฉบัง', 'BUSAN', 'LAEM CHABANG', '40HC', 'CNTR', 'USD', 1162, 0, 'N', '2026-01-01', '2026-12-31', 'SAMPLE = Dec invoice price'],
      ['S-SIN-THC', 'SINTOP', 'PORT', 'THC', 'THC', 'ค่า THC', '', '', '40HC', 'CNTR', 'THB', 4300, 0, 'N', '2026-01-01', '2026-12-31', 'SAMPLE = Dec invoice price'],
      ['S-SIN-DO', 'SINTOP', 'PORT', 'DO_FEE', 'D/O 발행비', 'ค่า D/O', '', '', '', 'BL', 'THB', 1600, 0, 'Y', '2026-01-01', '2026-12-31', 'SAMPLE'],
      ['S-SIN-HDL', 'SINTOP', 'PORT', 'HANDLING', '핸들링', 'ค่าดำเนินการ', '', '', '', 'BL', 'THB', 1000, 0, 'Y', '2026-01-01', '2026-12-31', 'SAMPLE'],
      ['S-SIN-CLN', 'SINTOP', 'PORT', 'CLEANING', '컨테이너 청소', 'ค่าล้างตู้', '', '', '40HC', 'CNTR', 'THB', 700, 0, 'Y', '2026-01-01', '2026-12-31', 'SAMPLE = Dec invoice price'],
      ['S-LXP-OF', 'LX PANTOS', 'TRANSPORT', 'OCEAN_FREIGHT', '해상운임 난샤→램차방', 'ค่าระวางเรือ หนานซา→แหลมฉบัง', 'NANSHA', 'LAEM CHABANG', '40HC', 'CNTR', 'USD', 691, 0, 'N', '2026-01-01', '2026-12-31', 'SAMPLE'],
      ['S-LXP-CG', 'LX PANTOS', 'PORT', 'CNTR_GUARANTEE', '컨테이너 보증료', 'ค่าประกันตู้', '', '', '40HC', 'CNTR', 'USD', 25, 0, 'N', '2026-01-01', '2026-12-31', 'SAMPLE'],
      ['S-LXP-THC', 'LX PANTOS', 'PORT', 'THC', 'THC', 'ค่า THC', '', '', '40HC', 'CNTR', 'THB', 4300, 0, 'Y', '2026-01-01', '2026-12-31', 'SAMPLE: Pantos adds VAT on THC'],
      ['S-LXP-CLN', 'LX PANTOS', 'PORT', 'CLEANING', '컨테이너 청소', 'ค่าล้างตู้', '', '', '40HC', 'CNTR', 'THB', 600, 0, 'Y', '2026-01-01', '2026-12-31', 'SAMPLE'],
      ['S-LXP-DOC', 'LX PANTOS', 'PORT', 'DOC_FEE', '서류비', 'ค่าเอกสาร', '', '', '', 'BL', 'THB', 1500, 0, 'Y', '2026-01-01', '2026-12-31', 'SAMPLE'],
      ['S-LXP-HDL', 'LX PANTOS', 'PORT', 'HANDLING', '핸들링', 'ค่าดำเนินการ', '', '', '', 'BL', 'THB', 1200, 0, 'Y', '2026-01-01', '2026-12-31', 'SAMPLE'],
      ['S-CJ-CC', 'CJ', 'CUSTOMS', 'CUSTOMS_CLEARANCE', '통관 수수료', 'ค่าพิธีการศุลกากร', '', '', '', '', 'THB', 930, 0, 'Y', '2026-01-01', '2026-12-31', 'SAMPLE: 930 first + 630 per extra? — confirm contract'],
      ['S-CJ-TRK', 'CJ', 'TRANSPORT', 'TRUCKING', '내륙운송 램차방→CDC', 'ขนส่ง แหลมฉบัง→CDC', 'LAEM CHABANG', 'CDC', '40HC', 'CNTR', 'THB', 7649, 0, 'Y', '2026-01-01', '2026-12-31', 'SAMPLE'],
      ['S-CJ-GP', 'CJ', 'PORT', 'GATE_PORT', '항만 게이트비', 'ค่าผ่านประตูท่าเรือ', '', '', '40HC', 'CNTR', 'THB', 100, 0, 'Y', '2026-01-01', '2026-12-31', 'SAMPLE'],
      ['S-CJ-GD', 'CJ', 'PORT', 'GATE_DEPOT', '반납 디포 게이트비', 'ค่าผ่านประตูลานคืนตู้', '', '', '40HC', 'CNTR', 'THB', 300, 0, 'Y', '2026-01-01', '2026-12-31', 'SAMPLE'],
      ['S-CJ-LD', 'CJ', 'PORT', 'LIFT_DEPOT', '디포 상하차', 'ค่ายกตู้ที่ลานคืนตู้', '', '', '40HC', 'CNTR', 'THB', 1400, 0, 'Y', '2026-01-01', '2026-12-31', 'SAMPLE'],
      // ── CJ domestic (CDC → DSC trucking · storage · handling) — SAMPLE prices
      ['SAMPLE-T01', 'CJ', 'TRANSPORT', 'TRUCK', 'CDC→DSC 4W(1.5톤)', 'ขนส่ง CDC→DSC รถ 4 ล้อ', 'CDC', 'DSC-BKK1', '4W', 'TRIP', 'THB', 1800, 0, 'N', '2026-01-01', '2026-12-31', 'SAMPLE price'],
      ['SAMPLE-T02', 'CJ', 'TRANSPORT', 'TRUCK', 'CDC→DSC 6W(5톤)', 'ขนส่ง CDC→DSC รถ 6 ล้อ', 'CDC', 'DSC-BKK1', '6W', 'TRIP', 'THB', 3200, 0, 'N', '2026-01-01', '2026-12-31', 'SAMPLE price'],
      ['SAMPLE-T03', 'CJ', 'TRANSPORT', 'TRUCK', 'CDC→DSC 4W(1.5톤) 공통', 'ขนส่ง รถ 4 ล้อ (ทั่วไป)', 'CDC', '', '4W', 'TRIP', 'THB', 2200, 0, 'N', '2026-01-01', '2026-12-31', 'SAMPLE: common rate, any destination'],
      ['SAMPLE-S01', 'CJ', 'STORAGE', 'STORAGE', '보관료 (팔레트·월)', 'ค่าเก็บรักษา (พาเลท/เดือน)', '', '', '', 'PLT_MONTH', 'THB', 350, 0, 'N', '2026-01-01', '2026-12-31', 'SAMPLE: avg pallets (15th & month end)'],
      ['SAMPLE-H01', 'CJ', 'HANDLING', 'HANDLING_IN', '입고 하역', 'ค่าขนถ่ายขาเข้า', '', '', '', 'PLT', 'THB', 60, 0, 'N', '2026-01-01', '2026-12-31', 'SAMPLE price'],
      ['SAMPLE-H02', 'CJ', 'HANDLING', 'HANDLING_OUT', '출고 하역', 'ค่าขนถ่ายขาออก', '', '', '', 'PLT', 'THB', 60, 300, 'N', '2026-01-01', '2026-12-31', 'SAMPLE: min charge 300'],
      ['SAMPLE-C01', 'CJ', 'OTHER', 'CUSTOMS_FEE', '통관 수수료 (건당 고정)', 'ค่าดำเนินพิธีการศุลกากร (ต่อใบขน)', '', '', '', 'FIXED', 'THB', 1500, 0, 'Y', '2026-01-01', '2026-12-31', 'SAMPLE: fixed per declaration, VAT 7%'],
    ],
    ItemMap: [
      ['', 'OCEAN FREIGHT', 'OCEAN_FREIGHT', 'MAP', ''],
      ['', 'TERMINAL HANDLING CHARGE', 'THC', 'MAP', ''],
      ['', 'D/O (DELIVERY ORDER FEE)', 'DO_FEE', 'MAP', ''],
      ['', 'D/O FEE', 'DO_FEE', 'MAP', ''],
      ['', 'HANDLING CHARGE', 'HANDLING', 'MAP', ''],
      ['', 'HANDLING FEE', 'HANDLING', 'MAP', ''],
      ['', 'CLEANING CHARGE', 'CLEANING', 'MAP', ''],
      ['', 'CONTAINER CLEANING FEE', 'CLEANING', 'MAP', ''],
      ['', 'DOCUMENT FEE', 'DOC_FEE', 'MAP', ''],
      ['', 'Serenity Premium Container Guarantee*', 'CNTR_GUARANTEE', 'MAP', ''],
      ['', 'CUSTOMS CLEARANCE CHARGE', 'CUSTOMS_CLEARANCE', 'MAP', ''],
      ['', 'TRUCKING CHARGE', 'TRUCKING', 'MAP', ''],
      ['', 'GATE CHARGE AT PORT', 'GATE_PORT', 'MAP', ''],
      ['', 'GATE CHARGE AT CARRIER DEPOT', 'GATE_DEPOT', 'MAP', ''],
      ['', 'LIFT ON/OFF CHARGE AT CARRIER DEPOT', 'LIFT_DEPOT', 'MAP', ''],
      ['', 'INSURANCE*', '', 'EXCLUDE', 'Cargo-value based premium — no fixed rate (HQ 검증제외)'],
      ['', 'CUSTOMS OVERTIME CHARGE', '', 'RECEIPT', 'Customs receipt (กศก.122)'],
      // ── CJ domestic (CDC → DSC trucking · storage · handling) — SAMPLE prices
      ['CJ', 'Transportation*', 'TRUCK', 'MAP', 'SAMPLE: CJ wording -> standard code'],
      ['CJ', 'Customs clearance fee', 'CUSTOMS_FEE', 'MAP', 'SAMPLE'],
      ['', 'OTHER CHARGE', '', 'EXCLUDE', 'Actual-cost / one-off item — no fixed rate (HQ 검증제외)'],
    ],
    RefAmounts: [
      ['STO-1004', 'TRUCK', 2500, 'N', 'SAMPLE: special trip agreed by mail'],
    ],
    Customs: [
      ['A0120691103776', 'HSLPUSLCH2611717', d('2026-11-12'), 42851, 800542, 0, new Date(), 'setup'],
      ['DFFR000019005', 'HSLPUSLCH2612767', d('2026-12-13'), 272751, 884955, 0, new Date(), 'setup'],
      ['A001-1-2612-00001', 'BL-SAMPLE-01', d('2026-12-03'), 12000, 25340, 0, new Date(), 'setup'],
    ],
    Charges: [
      // Sintop SI2611021 · HSLPUSLCH2611717 · 2026-11-11 · 40HC×5
      ['SAMPLE-01', '2026-11', 'SINTOP', 'SI2611021', 'HSLPUSLCH2611717', d('2026-11-11'), '', 'OCEAN FREIGHT', '', 'BUSAN', 'LAEM CHABANG', '40HC', 5, '40HC', 'USD', 5810, 33.81, 196436.10, '', '', new Date(), 'setup'],
      ['SAMPLE-02', '2026-11', 'SINTOP', 'SI2611021', 'HSLPUSLCH2611717', d('2026-11-11'), '', 'INSURANCE', '', '', '', '40HC', 1, 'B/L', 'USD', 60.04, 33.81, 2029.95, '', '', new Date(), 'setup'],
      ['SAMPLE-03', '2026-11', 'SINTOP', 'SI2611021', 'HSLPUSLCH2611717', d('2026-11-11'), '', 'TERMINAL HANDLING CHARGE', '', '', '', '40HC', 5, '40HC', 'THB', '', 1, 21950, '', '', new Date(), 'setup'],
      ['SAMPLE-04', '2026-11', 'SINTOP', 'SI2611021', 'HSLPUSLCH2611717', d('2026-11-11'), '', 'D/O (DELIVERY ORDER FEE)', '', '', '', '40HC', 1, 'B/L', 'THB', '', 1, 1600, 112, '', new Date(), 'setup'],
      ['SAMPLE-05', '2026-11', 'SINTOP', 'SI2611021', 'HSLPUSLCH2611717', d('2026-11-11'), '', 'HANDLING CHARGE', '', '', '', '40HC', 1, 'B/L', 'THB', '', 1, 1000, 70, '', new Date(), 'setup'],
      ['SAMPLE-06', '2026-11', 'SINTOP', 'SI2611021', 'HSLPUSLCH2611717', d('2026-11-11'), '', 'CLEANING CHARGE', '', '', '', '40HC', 5, '40HC', 'THB', '', 1, 3750, 262.5, '', new Date(), 'setup'],
      // LX Pantos ITH261200001727F · PLIGZ4H07990 · 2026-11-20 · 40HC×4
      ['SAMPLE-07', '2026-11', 'LX PANTOS', 'ITH261200001727F', 'PLIGZ4H07990', d('2026-11-20'), '', 'HANDLING CHARGE', '', '', '', '40HC', 1, '', 'THB', '', 1, 1200, 84, '', new Date(), 'setup'],
      ['SAMPLE-08', '2026-11', 'LX PANTOS', 'ITH261200001727F', 'PLIGZ4H07990', d('2026-11-20'), '', 'DOCUMENT FEE', '', '', '', '40HC', 1, '', 'THB', '', 1, 1500, 105, '', new Date(), 'setup'],
      ['SAMPLE-09', '2026-11', 'LX PANTOS', 'ITH261200001727F', 'PLIGZ4H07990', d('2026-11-20'), '', 'CONTAINER CLEANING FEE', '', '', '', '40HC', 4, '', 'THB', '', 1, 2400, 168, '', new Date(), 'setup'],
      ['SAMPLE-10', '2026-11', 'LX PANTOS', 'ITH261200001727F', 'PLIGZ4H07990', d('2026-11-20'), '', 'TERMINAL HANDLING CHARGE', '', '', '', '40HC', 4, '', 'THB', '', 1, 17200, 1204, '', new Date(), 'setup'],
      ['SAMPLE-11', '2026-11', 'LX PANTOS', 'ITH261200001727F', 'PLIGZ4H07990', d('2026-11-20'), '', 'Serenity Premium Container Guarantee destination', '', '', '', '40HC', 4, '', 'USD', '', 34.1263, 3412.63, 0, '', new Date(), 'setup'],
      ['SAMPLE-12', '2026-11', 'LX PANTOS', 'ITH261200001727F', 'PLIGZ4H07990', d('2026-11-20'), '', 'OCEAN FREIGHT', '', 'NANSHA', 'LAEM CHABANG', '40HC', 4, '', 'USD', '', 34.1263, 94325.09, 0, '', new Date(), 'setup'],
      // CJ INRTH261100609 · HSLPUSLCH2611717 · 2026-11-20 · 40HQ×5 (clearance + trucking + receipts)
      ['SAMPLE-13', '2026-11', 'CJ', 'INRTH261100609', 'HSLPUSLCH2611717', d('2026-11-20'), '', 'CUSTOMS CLEARANCE CHARGE', '', '', '', '', 1, '-', 'THB', '', 1, 930, 65.10, 'Service', new Date(), 'setup'],
      ['SAMPLE-14', '2026-11', 'CJ', 'INRTH261100609', 'HSLPUSLCH2611717', d('2026-11-20'), '', 'TRUCKING CHARGE', '', 'LAEM CHABANG', 'CDC', '', 5, '40HQ', 'THB', '', 1, 38245, 2677.15, 'Service', new Date(), 'setup'],
      ['SAMPLE-15', '2026-11', 'CJ', 'INRTH261100609', 'HSLPUSLCH2611717', d('2026-11-20'), '', 'GATE CHARGE AT PORT', '', '', '', '', 5, '40HQ', 'THB', '', 1, 500, 35, 'Service', new Date(), 'setup'],
      ['SAMPLE-16', '2026-11', 'CJ', 'INRTH261100609', 'HSLPUSLCH2611717', d('2026-11-20'), '', 'GATE CHARGE AT CARRIER DEPOT', '', '', '', '', 5, '40HQ', 'THB', '', 1, 1500, 105, 'Service', new Date(), 'setup'],
      ['SAMPLE-17', '2026-11', 'CJ', 'INRTH261100609', 'HSLPUSLCH2611717', d('2026-11-20'), '', 'LIFT ON/OFF CHARGE AT CARRIER DEPOT', '', '', '', '', 5, '40HQ', 'THB', '', 1, 7000, 490, 'Service', new Date(), 'setup'],
      ['SAMPLE-18', '2026-11', 'CJ', 'INRTH261100609', 'HSLPUSLCH2611717', d('2026-11-20'), '', 'CUSTOMS DOCUMENTATION FEE', '', '', '', '', 1, 'B/L', 'THB', '', 1, 200, 0, 'As per Receipt', new Date(), 'setup'],
      ['SAMPLE-19', '2026-11', 'CJ', 'INRTH261100609', 'HSLPUSLCH2611717', d('2026-11-20'), '', 'CUSTOMS OVERTIME CHARGE', '', '', '', '', 2, 'B/L', 'THB', '', 1, 400, 0, 'As per Receipt', new Date(), 'setup'],
      ['SAMPLE-20', '2026-11', 'CJ', 'INRTH261100609', 'HSLPUSLCH2611717', d('2026-11-20'), '', 'LIFT ON/OFF AT PORT', '', '', '', '', 5, '40HQ', 'THB', '', 1, 5350, 0, 'As per Receipt', new Date(), 'setup'],
      // Sintop SI2612040 · HSLPUSLCH2612767 · 2026-12-13 · 40HC×5
      ['SAMPLE-21', '2026-12', 'SINTOP', 'SI2612040', 'HSLPUSLCH2612767', d('2026-12-13'), '', 'OCEAN FREIGHT', '', 'BUSAN', 'LAEM CHABANG', '40HC', 5, '40HC', 'USD', 5810, 34.03, 197714.30, '', '', new Date(), 'setup'],
      ['SAMPLE-22', '2026-12', 'SINTOP', 'SI2612040', 'HSLPUSLCH2612767', d('2026-12-13'), '', 'INSURANCE', '', '', '', '40HC', 1, 'B/L', 'USD', 64.59, 34.03, 2198, '', '', new Date(), 'setup'],
      ['SAMPLE-23', '2026-12', 'SINTOP', 'SI2612040', 'HSLPUSLCH2612767', d('2026-12-13'), '', 'TERMINAL HANDLING CHARGE', '', '', '', '40HC', 5, '40HC', 'THB', '', 1, 21500, '', '', new Date(), 'setup'],
      ['SAMPLE-24', '2026-12', 'SINTOP', 'SI2612040', 'HSLPUSLCH2612767', d('2026-12-13'), '', 'D/O (DELIVERY ORDER FEE)', '', '', '', '40HC', 1, 'B/L', 'THB', '', 1, 1600, 112, '', new Date(), 'setup'],
      ['SAMPLE-25', '2026-12', 'SINTOP', 'SI2612040', 'HSLPUSLCH2612767', d('2026-12-13'), '', 'HANDLING CHARGE', '', '', '', '40HC', 1, 'B/L', 'THB', '', 1, 1000, 70, '', new Date(), 'setup'],
      ['SAMPLE-26', '2026-12', 'SINTOP', 'SI2612040', 'HSLPUSLCH2612767', d('2026-12-13'), '', 'CLEANING CHARGE', '', '', '', '40HC', 5, '40HC', 'THB', '', 1, 3500, 245, '', new Date(), 'setup'],
      // ── CJ domestic (CDC → DSC trucking · storage · handling) — SAMPLE prices
      ['SAMPLE-D01', '2026-12', 'CJ', 'INV-S-001', 'STO-1001', d('2026-12-05'), 'TRANSPORT', 'TRUCK', 'CDC to BKK1', 'CDC', 'DSC-BKK1', '4W', 1, 'TRIP', 'THB', '', '', 1800, '', '', new Date(), 'setup'],
      ['SAMPLE-D02', '2026-12', 'CJ', 'INV-S-001', 'STO-1002', d('2026-12-06'), 'TRANSPORT', 'TRUCK', 'CDC to BKK1', 'CDC', 'DSC-BKK1', '6W', 1, 'TRIP', 'THB', '', '', 3500, '', '', new Date(), 'setup'],
      ['SAMPLE-D03', '2026-12', 'CJ', 'INV-S-001', 'STO-1002', d('2026-12-06'), 'TRANSPORT', 'TRUCK', 'CDC to BKK1', 'CDC', 'DSC-BKK1', '6W', 1, 'TRIP', 'THB', '', '', 3500, '', '', new Date(), 'setup'],
      ['SAMPLE-D04', '2026-12', 'CJ', 'INV-S-002', 'STOR-2612', d('2026-12-31'), 'STORAGE', 'STORAGE', 'Storage Dec', '', '', '', 7300, 'PLT_MONTH', 'THB', '', '', 2555000, '', '', new Date(), 'setup'],
      ['SAMPLE-D05', '2026-12', 'CJ', 'INV-S-002', 'OUT-2612', d('2026-12-31'), 'HANDLING', 'HANDLING_OUT', 'Outbound', '', '', '', 3, 'PLT', 'THB', '', '', 300, '', '', new Date(), 'setup'],
      ['SAMPLE-D06', '2026-12', 'CJ', 'INV-S-003', 'A001-1-2612-00001', d('2026-12-03'), 'DUTY_VAT', 'DUTY_VAT', 'Duty+VAT advance', '', '', '', 1, '', 'THB', '', '', 37340, '', '', new Date(), 'setup'],
      ['SAMPLE-D07', '2026-12', 'CJ', 'INV-S-001', 'STO-1003', d('2026-12-07'), 'TRANSPORT', 'TRUCK', 'CDC to Chiang Mai', 'CDC', 'DSC-CNX', '6W', 1, 'TRIP', 'THB', '', '', 9000, '', '', new Date(), 'setup'],
      ['SAMPLE-D08', '2026-12', 'CJ', 'INV-S-003', 'A001-1-2612-00001', d('2026-12-03'), '', 'Customs clearance fee', '', '', '', '', 1, '', 'THB', '', '', 1500, 105, '', new Date(), 'setup'],
      ['SAMPLE-D09', '2026-12', 'CJ', 'INV-S-003', 'A001-1-2612-00001', d('2026-12-03'), '', 'OTHER CHARGE', 'Overtime', '', '', '', 1, '', 'THB', '', '', 800, '', '', new Date(), 'setup'],
      ['SAMPLE-D10', '2026-12', 'CJ', 'INV-S-001', 'STO-1004', d('2026-12-08'), 'TRANSPORT', 'Transportation 4W', '', 'CDC', 'DSC-BKK1', '4W', 1, 'TRIP', 'THB', '', '', 2500, '', '', new Date(), 'setup'],
      ['SAMPLE-D11', '2026-12', 'CJ', 'INV-S-001', 'STO-1005', d('2026-12-09'), 'TRANSPORT', 'TRUCK', 'CDC to Rayong', 'CDC', 'DSC-RYG', '4W', 1, 'TRIP', 'THB', '', '', 2200, '', '', new Date(), 'setup'],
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

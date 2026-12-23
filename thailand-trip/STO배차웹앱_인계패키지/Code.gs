/**
 * STO Request & Truck Dispatch Web App — Coway Thailand LC Team   (v0.1)
 * ---------------------------------------------------------------------------
 * Container-bound Apps Script: create it from the Google Sheet
 * (Extensions > Apps Script), paste Code.gs + Index.html + appsscript.json.
 *
 * First run (from the editor):  setup()          -> creates all tabs with sample data
 * Optional:                     setupTrigger()   -> collects DSC mails every 15 min
 * Deploy:                       Deploy > New deployment > Web app
 *
 * Rules (do not change without LC Manager approval):
 *  - Mails are NEVER sent automatically. The app only creates Gmail DRAFTS.
 *  - Mails to CJ / DSC are always written in Thai.
 *  - All master data lives in the sheet tabs, not in the code.
 */

const APP_VERSION = 'v0.1';

// Sheet tab names and headers (row 1). Change headers only together with the code.
const TABS = {
  Settings:  ['Key', 'Value', 'Note'],
  Vehicles:  ['VehicleId', 'NameKO', 'NameTH', 'LengthM', 'WidthM', 'HeightM', 'MaxKg'],
  Items:     ['Code', 'NameKO', 'NameTH', 'Type', 'QtyPerBox', 'BoxCBM', 'BoxKg'],
  DSC:       ['DscId', 'NameKO', 'NameTH', 'Email', 'Color', 'DefaultVehicle', 'Remark'],
  Requests:  ['ReqId', 'ReceivedAt', 'ShipDate', 'DscId', 'Code', 'ReqQty', 'AdjQty', 'Reason', 'Status', 'MailId'],
  AdjustLog: ['Time', 'User', 'ReqId', 'DscId', 'Code', 'ReqQty', 'AdjQty', 'Reason'],
  Dispatch:  ['Time', 'User', 'ShipDate', 'Kind', 'To', 'Subject', 'DraftId'],
};

/* =========================================================================
 * Web app entry
 * ========================================================================= */
function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('STO · Dispatch — Coway Thailand LC')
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

function settings_() {
  const o = {};
  readTab_('Settings').forEach(r => o[r.Key] = r.Value);
  return o;
}

function fmtDate_(d, pattern) {
  if (!(d instanceof Date)) return String(d || '');
  return Utilities.formatDate(d, 'Asia/Bangkok', pattern || 'yyyy-MM-dd');
}

/* =========================================================================
 * Data for the screen
 * ========================================================================= */
function getAppData() {
  const cfg = settings_();
  const items = {};
  readTab_('Items').forEach(r => items[r.Code] = {
    ko: r.NameKO, th: r.NameTH, type: r.Type, box: Number(r.QtyPerBox) || 1,
    cbm: Number(r.BoxCBM) || 0, kg: Number(r.BoxKg) || 0 });

  const veh = readTab_('Vehicles').map(r => ({
    id: r.VehicleId, ko: r.NameKO, th: r.NameTH,
    L: Number(r.LengthM), W: Number(r.WidthM), H: Number(r.HeightM), kg: Number(r.MaxKg) }));

  const all = readTab_('Requests');
  const open = all.filter(r => String(r.Status || 'OPEN').toUpperCase() === 'OPEN');

  // Base (reference) qty = average approved qty for the same DSC x item in the last N days.
  // TODO (backlog #1): replace with part grade Max / recommended qty.
  const days = Number(cfg.BaseDays) || 28;
  const since = new Date(Date.now() - days * 864e5);
  const hist = {};
  all.filter(r => String(r.Status).toUpperCase() === 'DONE' && new Date(r.ReceivedAt) >= since)
     .forEach(r => {
       const k = r.DscId + '|' + r.Code;
       (hist[k] = hist[k] || []).push(Number(r.AdjQty !== '' ? r.AdjQty : r.ReqQty) || 0);
     });

  const dscRows = readTab_('DSC');
  const firstAt = {};
  open.forEach(r => {
    const t = fmtDate_(new Date(r.ReceivedAt), 'HH:mm');
    if (!firstAt[r.DscId] || t < firstAt[r.DscId]) firstAt[r.DscId] = t;
  });
  const dsc = dscRows.filter(d => open.some(r => r.DscId === d.DscId)).map(d => ({
    id: d.DscId, ko: d.NameKO, th: d.NameTH, mail: d.Email, color: d.Color || '#0071E3',
    remark: d.Remark || '', at: firstAt[d.DscId] || '' }));

  const req = open.filter(r => items[r.Code]).map((r, i) => {
    const h = hist[r.DscId + '|' + r.Code];
    const base = h && h.length ? Math.round(h.reduce((a, b) => a + b, 0) / h.length) : Number(r.ReqQty);
    return { k: i, id: r.ReqId, dsc: r.DscId, code: r.Code, req: Number(r.ReqQty) || 0, base: base,
             adj: r.AdjQty === '' ? Number(r.ReqQty) || 0 : Number(r.AdjQty), reason: r.Reason === '' ? '' : String(r.Reason) };
  });
  const unknown = open.filter(r => !items[r.Code]).map(r => r.Code);

  const ship = open.length ? open[0].ShipDate : '';
  return {
    version: APP_VERSION,
    veh: veh, items: items, dsc: dsc, req: req, unknownCodes: [...new Set(unknown)],
    cfg: {
      over: Number(cfg.OverRatio) || 1.5,
      warn: Number(cfg.WarnRatio) || 1.2,
      eff: Number(cfg.EffectiveLoadPct) || 85,
      arrive: cfg.ArrivalTime || '10:00',
      cjTo: cfg.CJ_Email || '',
      cjCc: cfg.CC_Email || '',
      shipDate: ship instanceof Date ? fmtDate_(ship, 'dd/MM/yyyy') : String(ship || ''),
      lastFetch: cfg.LastFetch ? fmtDate_(new Date(cfg.LastFetch), 'dd/MM HH:mm') : '-',
    },
  };
}

/* =========================================================================
 * Save adjusted quantities  (list: [{id, adj, reason}])
 * ========================================================================= */
function saveAdjustments(list) {
  const sh = sheet_('Requests');
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const cId = head.indexOf('ReqId'), cAdj = head.indexOf('AdjQty'), cRs = head.indexOf('Reason');
  const data = sh.getDataRange().getValues();
  const pos = {};
  data.forEach((r, i) => { if (i) pos[r[cId]] = i; });
  const user = Session.getActiveUser().getEmail();
  const now = new Date();
  const log = [];
  list.forEach(x => {
    const i = pos[x.id];
    if (i === undefined) return;
    const row = data[i];
    const oldAdj = row[cAdj] === '' ? row[head.indexOf('ReqQty')] : row[cAdj];
    if (Number(oldAdj) === Number(x.adj) && String(row[cRs]) === String(x.reason)) return;
    sh.getRange(i + 1, cAdj + 1).setValue(Number(x.adj));
    sh.getRange(i + 1, cRs + 1).setValue(x.reason);
    log.push([now, user, x.id, row[head.indexOf('DscId')], row[head.indexOf('Code')],
              row[head.indexOf('ReqQty')], Number(x.adj), x.reason]);
  });
  if (log.length) sheet_('AdjustLog').getRange(sheet_('AdjustLog').getLastRow() + 1, 1, log.length, log[0].length).setValues(log);
  return log.length;
}

/* =========================================================================
 * Gmail DRAFT only — never send
 * ========================================================================= */
function createDraft(kind, to, subject, body) {
  if (!to) throw new Error('No recipient. Fill CJ_Email in Settings or Email in DSC tab.');
  const cfg = settings_();
  const opt = {};
  if (cfg.CC_Email) opt.cc = cfg.CC_Email;
  const d = GmailApp.createDraft(to, subject, body, opt);
  sheet_('Dispatch').appendRow([new Date(), Session.getActiveUser().getEmail(),
    getAppData().cfg.shipDate, kind, to, subject, d.getId()]);
  return d.getId();
}

/** Mark today's open requests as DONE after STO input is finished. */
function closeOpenRequests() {
  const sh = sheet_('Requests');
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const c = head.indexOf('Status') + 1;
  const v = sh.getRange(2, c, Math.max(sh.getLastRow() - 1, 1), 1).getValues();
  let n = 0;
  v.forEach(r => { if (String(r[0] || 'OPEN').toUpperCase() === 'OPEN') { r[0] = 'DONE'; n++; } });
  sh.getRange(2, c, v.length, 1).setValues(v);
  return n;
}

/* =========================================================================
 * Collect DSC request mails  (Gmail label in Settings: MailLabel)
 * v0.1 parser: mail BODY lines like  "P-1001  120"  or  "P-1001,120"  or "P-1001<TAB>120".
 * TODO (backlog #2): parse the real DSC mail / Excel attachment format.
 * ========================================================================= */
function collectMails() {
  const cfg = settings_();
  const labelName = cfg.MailLabel || 'DSC-STO';
  const doneName = labelName + '-DONE';
  const label = GmailApp.getUserLabelByName(labelName);
  if (!label) throw new Error('Gmail label not found: ' + labelName);
  const done = GmailApp.getUserLabelByName(doneName) || GmailApp.createLabel(doneName);

  const dscByMail = {};
  readTab_('DSC').forEach(d => String(d.Email).toLowerCase().split(/[,;\s]+/).forEach(m => { if (m) dscByMail[m] = d.DscId; }));
  const known = new Set(readTab_('Requests').map(r => r.MailId));
  const ship = nextShipDate_();
  const rows = [];

  GmailApp.search('label:' + labelName + ' -label:' + doneName, 0, 50).forEach(th => {
    th.getMessages().forEach(m => {
      const mid = m.getId();
      if (known.has(mid)) return;
      const from = (m.getFrom().match(/<([^>]+)>/) || [, m.getFrom()])[1].toLowerCase();
      const dsc = dscByMail[from];
      if (!dsc) return;                                   // unknown sender -> skip
      let n = 0;
      m.getPlainBody().split(/\r?\n/).forEach(line => {
        const x = line.trim().match(/^([A-Za-z0-9][\w-]{2,})[\s,;\t]+(?:.*?[\s,;\t]+)?(\d+)\s*$/);
        if (!x) return;
        n++;
        rows.push([mid + '-' + n, m.getDate(), ship, dsc, x[1].toUpperCase(), Number(x[2]), '', '', 'OPEN', mid]);
      });
    });
    th.addLabel(done);
  });

  if (rows.length) sheet_('Requests').getRange(sheet_('Requests').getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  setSetting_('LastFetch', new Date());
  return rows.length;
}

/** Next working day (skips Sat/Sun). TODO: Thai public holidays from Settings. */
function nextShipDate_() {
  const d = new Date(); d.setDate(d.getDate() + 1);
  while (d.getDay() === 0 || d.getDay() === 6) d.setDate(d.getDate() + 1);
  d.setHours(0, 0, 0, 0);
  return d;
}

function setSetting_(key, val) {
  const sh = sheet_('Settings');
  const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (v[i][0] === key) { sh.getRange(i + 1, 2).setValue(val); return; }
  sh.appendRow([key, val, '']);
}

/**
 * diagnose(): run from the editor when the screen shows 0 / empty.
 * Logs why requests are not shown (View > Logs / Execution log).
 */
function diagnose() {
  const out = [];
  Object.keys(TABS).forEach(n => {
    const sh = ss_().getSheetByName(n);
    out.push(n + ': ' + (sh ? (sh.getLastRow() - 1) + ' rows' : 'MISSING -> run setup()'));
  });
  const req = readTab_('Requests');
  const open = req.filter(r => String(r.Status || 'OPEN').toUpperCase() === 'OPEN');
  const dscIds = new Set(readTab_('DSC').map(d => d.DscId));
  const codes = new Set(readTab_('Items').map(i => i.Code));
  out.push('Requests OPEN: ' + open.length + ' / total ' + req.length);
  out.push('OPEN rows with DscId not in DSC tab: ' + [...new Set(open.filter(r => !dscIds.has(r.DscId)).map(r => r.DscId))].join(', '));
  out.push('OPEN rows with Code not in Items tab: ' + [...new Set(open.filter(r => !codes.has(r.Code)).map(r => r.Code))].join(', '));
  const cfg = settings_();
  const label = GmailApp.getUserLabelByName(cfg.MailLabel || 'DSC-STO');
  out.push('Gmail label ' + (cfg.MailLabel || 'DSC-STO') + ': ' + (label ? label.getThreads(0, 50).length + ' threads' : 'NOT FOUND'));
  out.push('LastFetch: ' + (cfg.LastFetch || 'never'));
  Logger.log(out.join('\n'));
  return out;
}

function setupTrigger() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'collectMails').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('collectMails').timeBased().everyMinutes(15).create();
}

/* =========================================================================
 * setup(): run once from the editor. Creates tabs + sample data (safe to re-run).
 * ========================================================================= */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());
  const sample = {
    Settings: [
      ['OverRatio', 1.5, 'Request / base > this = OVER (red)'],
      ['WarnRatio', 1.2, 'Request / base > this = WARN (amber)'],
      ['BaseDays', 28, 'Days of history for base qty'],
      ['EffectiveLoadPct', 85, 'Usable % of truck box'],
      ['ArrivalTime', '10:00', 'Arrival time written in CJ mail'],
      ['MailLabel', 'DSC-STO', 'Gmail label for DSC request mails'],
      ['CJ_Email', '', 'CJ transport team mail (comma separated)'],
      ['CC_Email', '', 'CC for all drafts (e.g. logistic@coway.co.th)'],
      ['LastFetch', '', 'auto'],
    ],
    Vehicles: [
      ['4W', '4W', 'รถ 4 ล้อ (4W)', 3.1, 1.75, 1.8, 1500],
      ['6W', '6W', 'รถ 6 ล้อ (6W)', 5.5, 2.2, 2.0, 5000],
    ],
    Items: [
      ['P-1001', '정수기 필터 세트 A', 'ชุดไส้กรองเครื่องกรองน้ำ A', 'part', 20, 0.315, 36],
      ['P-2001', '공기청정기 필터', 'ไส้กรองเครื่องฟอกอากาศ', 'part', 10, 0.42, 24],
      ['C-0001', '설치 호스 (10m)', 'สายยางติดตั้ง (10 ม.)', 'cons', 25, 0.35, 48],
    ],
    DSC: [
      ['DSC-BKK1', '방콕 1', 'กรุงเทพฯ 1', 'dsc.bkk1@example.co.th', '#0071E3', '4W', ''],
      ['DSC-NON', '논타부리', 'นนทบุรี', 'dsc.non@example.co.th', '#FF9F0A', '6W', 'รถ 6 ล้อ ติดลิฟต์ท้าย · On-Pallet'],
    ],
    Requests: [
      ['SAMPLE-1', new Date(), nextShipDate_(), 'DSC-BKK1', 'P-1001', 120, '', '', 'OPEN', 'SAMPLE'],
      ['SAMPLE-2', new Date(), nextShipDate_(), 'DSC-BKK1', 'C-0001', 100, '', '', 'OPEN', 'SAMPLE'],
      ['SAMPLE-3', new Date(), nextShipDate_(), 'DSC-NON', 'P-2001', 40, '', '', 'OPEN', 'SAMPLE'],
    ],
    AdjustLog: [], Dispatch: [],
  };
  Object.keys(TABS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (sh) return;                                   // never overwrite an existing tab
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, TABS[name].length).setValues([TABS[name]]).setFontWeight('bold').setBackground('#F5F5F7');
    sh.setFrozenRows(1);
    const rows = sample[name];
    if (rows && rows.length) sh.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  });
  Logger.log('setup done: ' + ss.getUrl());
}

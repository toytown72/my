/**
 * COWAY TH - Vendor shipment schedule (ETD/ETA) weekly request  v0.1 (pilot)
 * Container-bound to a Google Sheet. Owner = LC team Thai account (coway.co.th).
 *
 * Rules
 *  - Mails are created as Gmail DRAFTS only. A person checks and presses Send.
 *  - Master data (vendors, open POs) lives in the sheet. No hard-coding.
 *  - Do not rename tabs or header names (code reads them by name).
 *
 * Menu (sheet): COWAY ETD
 *   1. Create weekly request drafts   -> createWeeklyDrafts()
 *   2. Collect vendor replies         -> collectReplies()
 *   3. Show delayed / no-reply list   -> showIssues()
 */

const APP_VERSION = 'v0.1';
const SUBJECT_TAG = '[COWAY-TH ETD]';

const TABS = {
  Settings: ['Key', 'Value', 'Note'],
  Vendors:  ['VendorId', 'VendorName', 'Email', 'CC', 'Active', 'Remark'],
  OpenPO:   ['PONo', 'VendorId', 'ItemCode', 'ItemName', 'OrderQty', 'ShippedQty', 'RemainQty',
             'ReqETD', 'LatestETD', 'LatestETA', 'Status', 'LastReplyAt', 'Note'],
  Replies:  ['ReceivedAt', 'VendorId', 'PONo', 'ShipQty', 'ETD', 'ETA', 'Remark', 'From', 'MailId'],
  Log:      ['Time', 'Action', 'VendorId', 'Detail'],
};

const DEFAULT_SETTINGS = [
  ['SenderName', 'COWAY (Thailand) Logistic Control', 'Signature name'],
  ['CC_Email', '', 'Always CC (e.g. logistic@coway.co.th). Empty = none'],
  ['NoReplyDays', '7', 'No reply for N days after request -> NO_REPLY'],
  ['DelayDays', '3', 'LatestETD later than ReqETD by N+ days -> DELAY'],
  ['SearchDays', '21', 'How many days back to search replies'],
  ['LastRequest', '', 'Auto: last time drafts were created'],
  ['LastCollect', '', 'Auto: last time replies were collected'],
];

/* ---------------- menu ---------------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('COWAY ETD')
    .addItem('1. สร้างร่างอีเมลขอวันส่งของ (Create weekly drafts)', 'createWeeklyDrafts')
    .addItem('2. ดึงคำตอบจากซัพพลายเออร์ (Collect replies)', 'collectReplies')
    .addItem('3. รายการล่าช้า / ไม่ตอบ (Delayed / no reply)', 'showIssues')
    .addSeparator()
    .addItem('Setup (first time only)', 'setup')
    .addToUi();
}

/* ---------------- helpers ---------------- */
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet_(name) { return ss_().getSheetByName(name); }
function tz_() { return ss_().getSpreadsheetTimeZone() || 'Asia/Bangkok'; }
function fmt_(d, p) { return d ? Utilities.formatDate(new Date(d), tz_(), p || 'yyyy-MM-dd') : ''; }

function readTab_(name) {
  const sh = sheet_(name); if (!sh) throw new Error('Tab not found: ' + name + ' (run setup)');
  const v = sh.getDataRange().getValues(); const h = v.shift();
  return v.filter(r => r.join('') !== '').map((r, i) => {
    const o = { _row: i + 2 }; h.forEach((k, j) => o[k] = r[j]); return o;
  });
}
function col_(name, header) { return TABS[name].indexOf(header) + 1; }
function settings_() {
  const o = {}; readTab_('Settings').forEach(r => o[r.Key] = r.Value); return o;
}
function setSetting_(key, val) {
  const r = readTab_('Settings').find(x => x.Key === key);
  if (r) sheet_('Settings').getRange(r._row, 2).setValue(val);
}
function log_(action, vendor, detail) {
  sheet_('Log').appendRow([new Date(), action, vendor || '', detail || '']);
}
function remain_(po) {
  const v = Number(po.RemainQty);
  return isNaN(v) || po.RemainQty === '' ? Number(po.OrderQty || 0) - Number(po.ShippedQty || 0) : v;
}

/* ---------------- 1. weekly request drafts ---------------- */
function createWeeklyDrafts() {
  const cfg = settings_();
  const vendors = readTab_('Vendors').filter(v => String(v.Active).toUpperCase() !== 'N');
  const pos = readTab_('OpenPO').filter(p => remain_(p) > 0 && String(p.Status).toUpperCase() !== 'CLOSED');
  const today = fmt_(new Date());
  let made = 0;
  vendors.forEach(v => {
    const list = pos.filter(p => p.VendorId === v.VendorId);
    if (!list.length || !v.Email) return;
    const subject = `${SUBJECT_TAG} ${v.VendorName} - Weekly shipment schedule request (${today})`;
    const html = mailHtml_(v, list, cfg);
    const cc = [v.CC, cfg.CC_Email].filter(String).join(',');
    GmailApp.createDraft(String(v.Email), subject, mailText_(v, list, cfg), {
      htmlBody: html, cc: cc, name: cfg.SenderName || undefined,
    });
    log_('DRAFT', v.VendorId, list.length + ' PO lines');
    made++;
  });
  setSetting_('LastRequest', new Date());
  msg_(`สร้างร่างอีเมล ${made} ฉบับ — ตรวจใน Gmail > Drafts แล้วกดส่งเอง\n(${made} drafts created. Check Gmail Drafts and send manually.)`);
}

function mailRows_(list) {
  return list.map(p => [p.PONo, p.ItemCode, p.ItemName, p.OrderQty, p.ShippedQty || 0, remain_(p),
                        fmt_(p.ReqETD), fmt_(p.LatestETD)]);
}
function mailHtml_(v, list, cfg) {
  const th = ['PO No.', 'Item code', 'Item', 'Order qty', 'Shipped', 'Remaining', 'Required ETD', 'Last ETD you gave']
    .map(h => `<th style="border:1px solid #ccc;padding:4px 8px;background:#f2ede8">${h}</th>`).join('');
  const tr = mailRows_(list).map(r => '<tr>' + r.map(c =>
    `<td style="border:1px solid #ccc;padding:4px 8px">${c === '' ? '-' : c}</td>`).join('') + '</tr>').join('');
  const example = list.slice(0, 2).map(p => `${p.PONo} | ${remain_(p)} | 2027-01-15 | 2027-01-25 | `).join('<br>');
  return `<div style="font-family:Arial,sans-serif;font-size:13px">
<p>Dear ${v.VendorName} team,</p>
<p>This is the weekly request from COWAY (Thailand) for the shipment schedule of our open orders below.<br>
Please reply to this mail <b>by this Friday</b>.</p>
<table style="border-collapse:collapse;font-size:12px"><tr>${th}</tr>${tr}</table>
<p><b>How to reply</b> — one line per shipment, in this format (please keep the <b>|</b> sign):<br>
<code>PO No. | Ship qty | ETD (YYYY-MM-DD) | ETA (YYYY-MM-DD) | Remark</code></p>
<p style="background:#fff4d6;padding:6px 10px"><i>Example (please change to your real schedule):</i><br>${example}</p>
<p>· If one PO is shipped in several lots, write one line for each lot.<br>
· If the ETD is changed, please write the reason in Remark.</p>
<p>Thank you.<br>${cfg.SenderName || ''}</p></div>`;
}
function mailText_(v, list, cfg) {
  const rows = mailRows_(list).map(r => r.join(' / ')).join('\n');
  return `Dear ${v.VendorName} team,\n\nPlease reply with the shipment schedule of the open orders below by this Friday.\n\n` +
    `PO / Item code / Item / Order / Shipped / Remaining / Required ETD / Last ETD\n${rows}\n\n` +
    `Reply format (one line per shipment):\nPO No. | Ship qty | ETD (YYYY-MM-DD) | ETA (YYYY-MM-DD) | Remark\n\nThank you.\n${cfg.SenderName || ''}`;
}

/* ---------------- 2. collect replies ---------------- */
// One line: PO | qty | ETD | ETA | remark   (separator | , ; or tab; ETA and remark optional)
const LINE_RE = /^\s*([A-Za-z0-9][\w\-\/]{2,})\s*[|,;\t]\s*([\d,]+)\s*[|,;\t]\s*(\d{4}[-\/.]\d{1,2}[-\/.]\d{1,2})\s*(?:[|,;\t]\s*(\d{4}[-\/.]\d{1,2}[-\/.]\d{1,2})?\s*)?(?:[|,;\t]\s*(.*))?$/;

function parseReply_(body, poSet) {
  const out = [];
  String(body).split(/\r?\n/).forEach(line => {
    if (/^\s*>/.test(line)) return;                       // quoted old mail
    const m = line.replace(/ /g, ' ').match(LINE_RE);
    if (!m) return;
    const po = m[1].trim();
    if (poSet && !poSet.has(po)) return;                  // only known PO numbers
    out.push({ po: po, qty: Number(m[2].replace(/,/g, '')), etd: normDate_(m[3]),
               eta: m[4] ? normDate_(m[4]) : '', remark: (m[5] || '').trim() });
  });
  return out;
}
function normDate_(s) {
  const p = s.split(/[-\/.]/).map(Number);
  return `${p[0]}-${String(p[1]).padStart(2, '0')}-${String(p[2]).padStart(2, '0')}`;
}

function collectReplies() {
  const cfg = settings_();
  const vendors = readTab_('Vendors');
  const pos = readTab_('OpenPO');
  const poSet = new Set(pos.map(p => String(p.PONo)));
  const seen = new Set(readTab_('Replies').map(r => r.MailId + '#' + r.PONo + '#' + fmt_(r.ETD)));
  const me = Session.getActiveUser().getEmail().toLowerCase();
  const q = `subject:"${SUBJECT_TAG}" newer_than:${Number(cfg.SearchDays) || 21}d`;
  const add = []; let unread = 0;

  GmailApp.search(q).forEach(th => th.getMessages().forEach(m => {
    const from = (m.getFrom().match(/<([^>]+)>/) || [, m.getFrom()])[1].toLowerCase();
    if (from === me) return;
    const v = vendors.find(x => String(x.Email).toLowerCase().split(/[,;\s]+/).some(e =>
      e && (e === from || e.split('@')[1] === from.split('@')[1])));
    const lines = parseReply_(m.getPlainBody(), poSet);
    if (!lines.length) { unread++; log_('CHECK', v ? v.VendorId : '', 'No readable line: ' + from + ' / ' + m.getSubject()); return; }
    lines.forEach(l => {
      const key = m.getId() + '#' + l.po + '#' + l.etd;
      if (seen.has(key)) return; seen.add(key);
      add.push([m.getDate(), v ? v.VendorId : '', l.po, l.qty, l.etd, l.eta, l.remark, from, m.getId()]);
    });
  }));

  if (add.length) {
    const sh = sheet_('Replies');
    sh.getRange(sh.getLastRow() + 1, 1, add.length, add[0].length).setValues(add);
  }
  updateOpenPO_();
  setSetting_('LastCollect', new Date());
  msg_(`เพิ่มคำตอบ ${add.length} บรรทัด / อ่านไม่ได้ ${unread} ฉบับ (ดูแท็บ Log)\n(${add.length} lines added, ${unread} mails need manual check — see Log)`);
}

// Latest reply per PO -> OpenPO LatestETD / LatestETA / Status
function updateOpenPO_() {
  const cfg = settings_();
  const delayDays = Number(cfg.DelayDays) || 3, noReplyDays = Number(cfg.NoReplyDays) || 7;
  const lastReq = cfg.LastRequest ? new Date(cfg.LastRequest) : null;
  const rep = readTab_('Replies');
  const sh = sheet_('OpenPO');
  readTab_('OpenPO').forEach(p => {
    if (String(p.Status).toUpperCase() === 'CLOSED') return;
    const rs = rep.filter(r => String(r.PONo) === String(p.PONo))
                  .sort((a, b) => new Date(b.ReceivedAt) - new Date(a.ReceivedAt));
    let status = 'WAIT', etd = p.LatestETD, eta = p.LatestETA, last = p.LastReplyAt;
    if (rs.length) {
      const latestMail = rs[0].MailId;
      const lots = rs.filter(r => r.MailId === latestMail);               // split shipment = several lines
      etd = lots.map(r => fmt_(r.ETD)).sort()[0]; eta = lots.map(r => fmt_(r.ETA)).filter(String).sort()[0] || '';
      last = rs[0].ReceivedAt;
      const lateBy = p.ReqETD ? (new Date(etd) - new Date(p.ReqETD)) / 864e5 : 0;
      status = lateBy >= delayDays ? 'DELAY' : 'OK';
    }
    if (lastReq && (!last || new Date(last) < lastReq) &&
        (new Date() - lastReq) / 864e5 >= noReplyDays) status = 'NO_REPLY';
    sh.getRange(p._row, col_('OpenPO', 'LatestETD'), 1, 4).setValues([[etd || '', eta || '', status, last || '']]);
  });
}

/* ---------------- 3. issues ---------------- */
function showIssues() {
  const list = readTab_('OpenPO').filter(p => ['DELAY', 'NO_REPLY'].includes(String(p.Status)));
  const txt = list.length ? list.map(p =>
    `${p.Status} | ${p.VendorId} | ${p.PONo} | ${p.ItemName} | ETD ${fmt_(p.ReqETD)} → ${fmt_(p.LatestETD) || '-'}`).join('\n')
    : 'ไม่มีรายการล่าช้า (No delayed / no-reply PO)';
  msg_(txt);
}

function msg_(t) {
  try { SpreadsheetApp.getUi().alert(t); } catch (e) { Logger.log(t); }   // trigger run has no UI
}

/* ---------------- triggers ---------------- */
// Monday 09:00 drafts, daily 13:00 collect
function setupTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('createWeeklyDrafts').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(9).create();
  ScriptApp.newTrigger('collectReplies').timeBased().everyDays(1).atHour(13).create();
  msg_('Trigger set: Mon 09:00 drafts / daily 13:00 collect');
}

/* ---------------- setup (never overwrites existing tabs) ---------------- */
function setup() {
  const ss = ss_();
  Object.keys(TABS).forEach(name => {
    if (ss.getSheetByName(name)) return;
    const sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, TABS[name].length).setValues([TABS[name]]).setFontWeight('bold').setBackground('#f2ede8');
    sh.setFrozenRows(1);
    if (name === 'Settings') sh.getRange(2, 1, DEFAULT_SETTINGS.length, 3).setValues(DEFAULT_SETTINGS);
    if (name === 'Vendors') sh.getRange(2, 1, 1, 6).setValues([['V001', 'Sample Vendor Co., Ltd.', 'sample@vendor.com', '', 'Y', 'Delete this sample row']]);
    if (name === 'OpenPO') {
      sh.getRange(2, 1, 2, 13).setValues([
        ['PO-SAMPLE-1', 'V001', '113152', 'Sample item A', 1200, 540, '', '2027-01-10', '', '', '', '', 'Delete'],
        ['PO-SAMPLE-2', 'V001', '113806', 'Sample item B', 300, 0, '', '2027-01-20', '', '', '', '', 'Delete'],
      ]);
      sh.getRange('G2:G1000').setFormula('=IF(A2="","",E2-N(F2))');
      const rng = sh.getRange('K2:K1000');
      sh.setConditionalFormatRules([
        SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('DELAY').setBackground('#fde2e2').setRanges([rng]).build(),
        SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('NO_REPLY').setBackground('#fff4d6').setRanges([rng]).build(),
        SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('OK').setBackground('#e3f4e8').setRanges([rng]).build(),
      ]);
    }
  });
  const s1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('ชีต1') || ss.getSheetByName('시트1');
  if (s1 && ss.getSheets().length > 1 && s1.getLastRow() === 0) ss.deleteSheet(s1);
  onOpen();
  msg_('Setup done ' + APP_VERSION + ' — fill Vendors / OpenPO, then menu 1.');
}

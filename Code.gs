/**
 * REGEN SALES FORECAST — Inquiries & Forecast Tracker — Google Apps Script backend
 * ---------------------------------------------------------------------------------
 * Each sales executive keeps their own inquiries / deals up to date (stage, probability,
 * expected close, next action). The Sales Lead sees every deal and the whole team's
 * pipeline, can change or re-assign any deal, and manages the team.
 * Alerts: phone notifications (Firebase Cloud Messaging), email, and a morning summary.
 * Built the same way as Regen360° (Regen-Hotline) so the two can be linked later
 * (deals already have a "Hotline Ref" column and "Hotline" lead source).
 *
 * Setup (once):  open this script from the Google Sheet
 *   (Extensions > Apps Script), paste this file, Save, then run setup().
 *   For phone notifications add FCM_CONFIG, FCM_VAPID, FCM_SERVICE_ACCOUNT (see README).
 *   Then Deploy > New deployment > Web app
 *     Execute as: Me    Who has access: Anyone
 *   Copy the /exec URL into the app (index.html, API_URL_DEFAULT).
 *
 * © Regen Renewables (Pvt) Ltd. Confidential — internal use only.
 * Developed by K U S Panagoda.
 */

// ===================== SETTINGS =====================
const CFG = {
  TZ: 'Asia/Colombo',
  APP_URL: 'https://udithapana.github.io/Regen-Sales-Forecast/',
  APP_NAME: 'Regen Sales Forecast',
  TOKEN_DAYS: 60               // stay signed in on a phone for 60 days
};
const BACKEND_VERSION = '1.0';

const SHEET = { opp: 'Opportunities', log: 'Log', staff: 'Staff', lists: 'Lists', settings: 'Settings', devices: 'Devices' };

// [app key, sheet header, type]. Columns A … W follow the old "Forecast Tracker" Excel, so the Summary tab formulas keep working.
const F = [
  ['id', 'Opportunity ID'], ['quoteNo', 'Quotation No.'], ['customer', 'Opportunity / Customer'], ['exec', 'Sales Executive'],
  ['product', 'Product / Solution'], ['category', 'Sales Category'], ['kw', 'Capacity (kW)', 'num'], ['amount', 'Forecast Amount (LKR)', 'num'],
  ['stage', 'Sales Stage'], ['prob', 'Probability (%)', 'num'], ['finance', 'Financial Ability'], ['grid', 'Grid Availability'],
  ['elecAcc', 'Electricity Acc.'], ['roof', 'Roof Suitability'], ['prospect', 'Prospect Yes/No'], ['closeDate', 'Expected Close', 'date'],
  ['weighted', 'Weighted Forecast (LKR)', 'num'], ['fMonth', 'Forecast Month', 'month'], ['status', 'Status'], ['lastUpdate', 'Last Update', 'dt'],
  ['nextAction', 'Next Action'], ['nextDate', 'Next Action Date', 'date'], ['quality', 'Data Quality'], ['flag', 'Follow-up Flag'],
  ['contact', 'Contact Person'], ['mobile', 'Mobile', 'phone'], ['email', 'Email'], ['location', 'Location / Site'], ['source', 'Lead Source'],
  ['inquiryDate', 'Inquiry Date', 'date'], ['hotlineRef', 'Hotline Ref'], ['lostReason', 'Lost / Hold Reason'], ['notes', 'Remarks'],
  ['closedDate', 'Won / Lost Date', 'date'], ['createdAt', 'Created At', 'dt'], ['createdBy', 'Created By'], ['updatedBy', 'Updated By'],
  ['sourceRef', 'Imported From']
];
const HEADERS = F.map(f => f[1]);
const FT = {}; F.forEach(f => { FT[f[0]] = f[2] || 'text'; });
const LABEL = {}; F.forEach(f => { LABEL[f[0]] = f[1]; });
const LONG_FIELDS = ['nextAction', 'notes'];
const NUM_FORMAT = { date: 'dd-mmm-yyyy', month: 'mmm yyyy', dt: 'dd-mmm-yyyy hh:mm' };

const LOG_HEADERS = ['Time', 'Opportunity ID', 'By', 'Action', 'Detail'];
const STAFF_HEADERS = ['Name', 'Role', 'Email', 'WhatsApp', 'PIN', 'Active'];
const DEVICE_HEADERS = ['Name', 'Token', 'Updated', 'Device'];
const MAX_DEVICES_PER_PERSON = 6;
const SETTINGS_HEADERS = ['Setting', 'Value', 'Notes'];
const LIST_HEADERS = ['Product / Solution', 'Sales Category', 'Sales Stage', 'Default Probability (%)', 'Status', 'Lead Source', 'Qualification', 'Lost / Hold Reason'];
const DEFAULT_LISTS = {
  'Product / Solution': ['Domestic 1 Roof Top', 'Domestic 2 Roof Top', 'Domestic HYBRID RT', 'Commercial Roof Top', 'Commercial BESS RT', 'Industrial RT',
    'Industrial BESS RT', 'Roof Rental', 'Ground Mount', 'BESS - Peak Shaving', 'O & M', 'EV Charging', 'Other'],
  'Sales Category': ['Residential', 'Commercial', 'Industrial', 'Government', 'Utility', 'Personal Investor', 'Other'],
  'Sales Stage': ['Identified Need', 'Opportunity', 'Needs Analysis', 'Solution Proposed', 'Written Proposal', 'Verbal Approval', 'Formal Approval',
    'Budget Validated', 'PI Issued', 'PO Received', 'Goods Delivered', 'Installation in Progress', 'Installation Complete', 'Commissioning', 'On Hold', 'Lost'],
  'Default Probability (%)': [10, 20, 30, 40, 50, 60, 75, 80, 90, 100, 100, 100, 100, 100, '', 0],
  'Status': ['Open', 'Committed', 'On Hold', 'Won', 'Lost'],
  'Lead Source': ['Hotline', 'Cold Call', 'Social Media', 'Management Referral', 'Client Referral', 'Existing Client', 'Newspaper Advertisement', 'Website', 'Exhibition', 'Other'],
  'Qualification': ['Yes', 'No', 'NA', 'To check'],
  'Lost / Hold Reason': ['Price', 'Budget / funding', 'Lost to competitor', 'Tariff / CEB policy', 'Roof / site issue', 'Customer not responding', 'Project postponed', 'Other']
};
const DEFAULT_SETTINGS = [
  ['Not updated after (days)', 7, 'Open / Committed deals are flagged NOT UPDATED when Last Update is older than this (weekly update rule)'],
  ['Daily summary hour', 8, 'Hour (0-23, Sri Lanka time) for the morning summary. Not sent on Sundays.'],
  ['Weekly update day', 'Monday', 'On this morning each executive is emailed the deals they must update, and Management gets the weekly summary'],
  ['App URL', CFG.APP_URL, 'Link used in emails and phone notifications']
];
const LIVE = ['Open', 'Committed', 'On Hold'];   // deals still being worked
const PIPE = ['Open', 'Committed'];              // deals counted in the forecast
const DONE = ['Won', 'Lost'];
const ROLE_LABEL = { lead: 'Sales Lead', member: 'Sales Executive', viewer: 'Management (view only)' };

// ===================== ONE-TIME SETUP =====================
function setup() {
  const ss = SpreadsheetApp.getActive();
  const p = PropertiesService.getScriptProperties();
  p.setProperty('SHEET_ID', ss.getId());
  ss.setSpreadsheetTimeZone(CFG.TZ);
  ensureSheet_(ss, SHEET.opp, HEADERS);
  ensureSheet_(ss, SHEET.log, LOG_HEADERS);
  ensureSheet_(ss, SHEET.staff, STAFF_HEADERS);
  ensureSheet_(ss, SHEET.devices, DEVICE_HEADERS);
  if (!ss.getSheetByName(SHEET.lists)) {
    const sh = ss.insertSheet(SHEET.lists);
    const rows = Math.max.apply(null, LIST_HEADERS.map(h => DEFAULT_LISTS[h].length));
    const v = [LIST_HEADERS];
    for (let i = 0; i < rows; i++) v.push(LIST_HEADERS.map(h => DEFAULT_LISTS[h][i] === undefined ? '' : DEFAULT_LISTS[h][i]));
    sh.getRange(1, 1, v.length, LIST_HEADERS.length).setValues(v);
  }
  if (!ss.getSheetByName(SHEET.settings)) {
    const sh = ss.insertSheet(SHEET.settings);
    sh.getRange(1, 1, 1, 3).setValues([SETTINGS_HEADERS]);
    sh.getRange(2, 1, DEFAULT_SETTINGS.length, 3).setValues(DEFAULT_SETTINGS);
  }
  // Staff: give everyone a PIN if blank
  const st = ss.getSheetByName(SHEET.staff);
  const v = st.getDataRange().getValues();
  const h = v[0].map(x => String(x).trim());
  const cPin = h.indexOf('PIN'), cAct = h.indexOf('Active');
  for (let i = 1; i < v.length; i++) {
    if (!String(v[i][0] || '').trim()) continue;
    if (!String(v[i][cPin]).trim()) st.getRange(i + 1, cPin + 1).setValue("'" + (1000 + Math.floor(Math.random() * 9000)));
    if (!String(v[i][cAct]).trim()) st.getRange(i + 1, cAct + 1).setValue('Yes');
  }
  secret_();
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'tick') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('tick').timeBased().everyHours(1).create();
  tick();
  showSettings();
}

/** Run any time to see PINs and the notification set-up in the log. */
function showSettings() {
  staffRows_().forEach(s => Logger.log(s.name + ' | ' + s.roleLabel + ' (' + s.role + ') | PIN ' + s.pin + (s.active ? '' : ' | INACTIVE')));
  Logger.log('Deals in the sheet: ' + readDeals_().length);
  pushStatus();
}

/** Sends a test notification + email to every active staff member (phones with notifications on, and inboxes). */
function testAlerts() {
  staffRows_().filter(s => s.active).forEach(s => notify_([s.name], CFG.APP_NAME + ' test', 'Alerts are working for ' + s.name, { email: true }));
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
    return sh;
  }
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const have = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(x => String(x).trim());
  const missing = headers.filter(x => have.indexOf(x) < 0);
  if (missing.length) sh.getRange(1, (have.join('') ? lastCol : 0) + 1, 1, missing.length).setValues([missing]).setFontWeight('bold');
  return sh;
}

// ===================== WEB API =====================
function doGet() {
  return json_({ ok: true, data: { service: CFG.APP_NAME, version: BACKEND_VERSION } });
}

function doPost(e) {
  try {
    const b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const a = b.action;
    if (a === 'names') return json_({ ok: true, data: staffRows_().filter(s => s.active).map(s => s.name) });
    if (a === 'login') return json_({ ok: true, data: login_(b.name, b.pin) });
    const user = auth_(b.token);
    let data;
    switch (a) {
      case 'boot':      data = boot_(user); break;
      case 'deals':     data = dealsFor_(user); break;
      case 'create':    data = withLock_(() => createDeal_(user, b.deal || {})); break;
      case 'update':    data = withLock_(() => updateDeal_(user, b.id, b.changes || {}, b.comment, !!b.reviewed)); break;
      case 'remove':    data = withLock_(() => removeDeal_(user, b.id)); break;
      case 'log':       data = readLog_(user, b.id); break;
      case 'changePin': data = withLock_(() => changePin_(user, b.oldPin, b.newPin)); break;
      case 'pushConfig':     data = pushConfig_(user); break;
      case 'pushRegister':   data = withLock_(() => pushRegister_(user, b.token_fcm, b.device)); break;
      case 'pushUnregister': data = withLock_(() => pushUnregister_(user, b.token_fcm)); break;
      case 'pushTest':       data = pushTest_(user); break;
      case 'staffList':      data = staffList_(user); break;
      case 'staffSave':      data = withLock_(() => staffSave_(user, b.member || {})); break;
      case 'staffPin':       data = withLock_(() => staffPin_(user, b.name)); break;
      default: throw new Error('Unknown action');
    }
    return json_({ ok: true, data: data });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try { return fn(); } finally { lock.releaseLock(); }
}

// ===================== HELPERS =====================
function book_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActive();
}
function sh_(name) {
  const s = book_().getSheetByName(name);
  if (!s) throw new Error('Sheet "' + name + '" is missing — run setup()');
  return s;
}
function clean_(s, max) {
  let t = String(s === undefined || s === null ? '' : s).trim().slice(0, max || 300);
  if (/^[=+@]/.test(t)) t = "'" + t;   // never let typed text become a formula
  return t;
}
function digits_(s) { return String(s || '').replace(/\D/g, ''); }
function eq_(a, b) { return !!a && !!b && String(a).trim().toLowerCase() === String(b).trim().toLowerCase(); }
function fmt_(d) { return d ? Utilities.formatDate(new Date(d), CFG.TZ, 'd MMM yyyy, h:mm a') : ''; }
function day_(d) { return Utilities.formatDate(d || new Date(), CFG.TZ, 'yyyy-MM-dd'); }
function dayTxt_(s) { return s ? Utilities.formatDate(Utilities.parseDate(String(s).slice(0, 10), CFG.TZ, 'yyyy-MM-dd'), CFG.TZ, 'd MMM yyyy') : ''; }
function monthTxt_(s) { return s ? Utilities.formatDate(Utilities.parseDate(String(s).slice(0, 7) + '-01', CFG.TZ, 'yyyy-MM-dd'), CFG.TZ, 'MMM yyyy') : ''; }
function esc_(s) { return String(s === undefined || s === null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])); }
function money_(n) { return n === '' || n === null || n === undefined ? '' : 'LKR ' + Math.round(Number(n) || 0).toLocaleString('en-US'); }
function mn_(n) { return 'LKR ' + ((Number(n) || 0) / 1e6).toFixed(1) + ' Mn'; }

function settings_() {
  const out = {};
  const sh = book_().getSheetByName(SHEET.settings);
  if (sh) sh.getDataRange().getValues().slice(1).forEach(r => { if (String(r[0]).trim()) out[String(r[0]).trim()] = r[1]; });
  DEFAULT_SETTINGS.forEach(d => { if (out[d[0]] === undefined || out[d[0]] === '') out[d[0]] = d[1]; });
  return out;
}
function staleDays_(st) { const n = Number((st || settings_())['Not updated after (days)']); return n > 0 ? n : 7; }
function appUrl_() { return String(settings_()['App URL'] || CFG.APP_URL); }

/** Lists tab → { header: [items] } plus { probs: {stage: %} } from the Sales Stage / Default Probability columns. */
function lists_() {
  const sh = book_().getSheetByName(SHEET.lists);
  const out = {};
  LIST_HEADERS.forEach(h => { out[h] = DEFAULT_LISTS[h].slice(); });
  let probs = {};
  DEFAULT_LISTS['Sales Stage'].forEach((s, i) => { probs[s] = DEFAULT_LISTS['Default Probability (%)'][i]; });
  if (sh) {
    const v = sh.getDataRange().getValues();
    const hdr = v[0].map(x => String(x).trim());
    LIST_HEADERS.forEach(h => {
      const c = hdr.indexOf(h);
      if (c < 0 || h === 'Default Probability (%)') return;
      const items = [];
      for (let i = 1; i < v.length; i++) { const x = String(v[i][c] === undefined ? '' : v[i][c]).trim(); if (x && items.indexOf(x) < 0) items.push(x); }
      if (items.length) out[h] = items;
    });
    const cs = hdr.indexOf('Sales Stage'), cp = hdr.indexOf('Default Probability (%)');
    if (cs >= 0 && cp >= 0) {
      probs = {};
      for (let i = 1; i < v.length; i++) {
        const s = String(v[i][cs] || '').trim(); if (!s) continue;
        let n = v[i][cp];
        n = n === '' || n === null ? '' : Number(n) <= 1 && String(n).indexOf('%') < 0 && Number(n) > 0 ? Math.round(Number(n) * 100) : Number(String(n).replace('%', ''));
        probs[s] = n === '' || isNaN(n) ? '' : n;
      }
    }
  }
  delete out['Default Probability (%)'];
  out.probs = probs;
  return out;
}

// ===================== STAFF / LOGIN =====================
function roleOf_(txt) {
  txt = String(txt || '');
  if (/lead|head of sales|sales manager|admin/i.test(txt)) return 'lead';
  if (/manag|view|ceo|cto|director|chair/i.test(txt)) return 'viewer';
  return 'member';
}
function staffRows_() {
  const sh = book_().getSheetByName(SHEET.staff);
  if (!sh) return [];
  const v = sh.getDataRange().getValues();
  const disp = sh.getDataRange().getDisplayValues();
  const h = v[0].map(x => String(x).trim());
  const c = k => h.indexOf(k);
  const out = [];
  for (let i = 1; i < v.length; i++) {
    const name = String(v[i][0] || '').trim();
    if (!name) continue;
    const roleTxt = String(v[i][c('Role')] || '').trim();
    out.push({
      row: i + 1, name: name, role: roleOf_(roleTxt), roleLabel: roleTxt || 'Sales Executive',
      email: String(v[i][c('Email')] || '').trim(),
      wa: waNumber_(disp[i][c('WhatsApp')]),
      pin: String(disp[i][c('PIN')] || '').trim(),
      active: !/^(no|n|false|0)$/i.test(String(v[i][c('Active')] || 'Yes').trim())
    });
  }
  return out;
}
function leadNames_() { return staffRows_().filter(s => s.active && s.role === 'lead').map(s => s.name); }
function waNumber_(s) {
  let d = digits_(s);
  if (!d) return '';
  if (d.length === 9) d = '94' + d;
  else if (d.length === 10 && d[0] === '0') d = '94' + d.slice(1);
  return d;
}
function secret_() {
  const p = PropertiesService.getScriptProperties();
  let s = p.getProperty('TOKEN_SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('TOKEN_SECRET', s); }
  return s;
}
function sign_(s) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(String(s), secret_())).replace(/=+$/, '');
}
function makeToken_(s) {
  const payload = Utilities.base64EncodeWebSafe(s.name + '|' + (Date.now() + CFG.TOKEN_DAYS * 864e5) + '|' + sign_('pin:' + s.pin).slice(0, 8)).replace(/=+$/, '');
  return payload + '.' + sign_(payload);
}
function login_(name, pin) {
  const s = staffRows_().find(x => x.active && x.name.toLowerCase() === String(name || '').trim().toLowerCase());
  if (!s) throw new Error('Name not found in the staff list');
  const cache = CacheService.getScriptCache(), k = 'fail_' + s.row;
  const fails = Number(cache.get(k) || 0);
  if (fails >= 8) throw new Error('Too many wrong PINs. Try again in 15 minutes.');
  if (!s.pin || String(pin || '').trim() !== s.pin) { cache.put(k, String(fails + 1), 900); throw new Error('Wrong PIN'); }
  cache.remove(k);
  return { token: makeToken_(s), user: publicUser_(s) };
}
function auth_(token) {
  const parts = String(token || '').split('.');
  if (parts.length !== 2 || sign_(parts[0]) !== parts[1]) throw new Error('Please sign in again');
  const raw = Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0] + '==='.slice((parts[0].length + 3) % 4))).getDataAsString().split('|');
  if (Number(raw[1]) < Date.now()) throw new Error('Please sign in again');
  const s = staffRows_().find(x => x.active && x.name === raw[0]);
  if (!s || sign_('pin:' + s.pin).slice(0, 8) !== raw[2]) throw new Error('Please sign in again');
  return publicUser_(s);
}
function publicUser_(s) { return { name: s.name, role: s.role, roleLabel: s.roleLabel }; }
function changePin_(user, oldPin, newPin) {
  const s = staffRows_().find(x => x.name === user.name);
  if (String(oldPin || '').trim() !== s.pin) throw new Error('Current PIN is wrong');
  if (!/^\d{4,6}$/.test(String(newPin || ''))) throw new Error('New PIN must be 4 to 6 digits');
  const sh = sh_(SHEET.staff);
  const c = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(x => String(x).trim()).indexOf('PIN');
  sh.getRange(s.row, c + 1).setValue("'" + newPin);
  s.pin = String(newPin);
  return { token: makeToken_(s) };
}

// ===================== DEAL TABLE =====================
function table_() {
  const sh = sh_(SHEET.opp);
  const lastCol = sh.getLastColumn(), last = sh.getLastRow();
  const hdr = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(x => String(x).trim());
  if (F.some(f => hdr.indexOf(f[1]) < 0)) { ensureSheet_(book_(), SHEET.opp, HEADERS); return table_(); }   // new columns added by an update
  const idx = {};
  F.forEach(f => { idx[f[0]] = hdr.indexOf(f[1]); });
  const rng = last > 1 ? sh.getRange(2, 1, last - 1, lastCol) : null;
  return { sh: sh, lastCol: lastCol, idx: idx, rows: rng ? rng.getValues() : [], disp: rng ? rng.getDisplayValues() : [] };
}
function outVal_(v, d, type) {
  if (v === '' || v === null || v === undefined) return '';
  if (type === 'phone') return String(d).trim();
  if (v instanceof Date) {
    if (type === 'date') return Utilities.formatDate(v, CFG.TZ, 'yyyy-MM-dd');
    if (type === 'month') return Utilities.formatDate(v, CFG.TZ, 'yyyy-MM');
    return v.toISOString();
  }
  if (type === 'num') { const n = Number(String(v).replace(/[^0-9.\-]/g, '')); return isNaN(n) || String(v).trim() === '' ? '' : n; }
  if (type === 'date') { const s = String(v).trim(); return /^\d{4}-\d{2}-\d{2}/.test(s) ? s.slice(0, 10) : ''; }
  if (type === 'month') { const s = String(v).trim(); return /^\d{4}-\d{2}/.test(s) ? s.slice(0, 7) : ''; }
  return String(v).trim();
}
function rowDeal_(t, i) {
  const o = { _row: i + 2 };
  F.forEach(f => { const c = t.idx[f[0]]; o[f[0]] = c < 0 ? '' : outVal_(t.rows[i][c], t.disp[i][c], FT[f[0]]); });
  return o;
}
function readDeals_() {
  const t = table_(), out = [];
  for (let i = 0; i < t.rows.length; i++) if (String(t.rows[i][t.idx.id]).trim()) { const d = rowDeal_(t, i); delete d._row; out.push(d); }
  return out;
}
function findDeal_(t, id) {
  for (let i = 0; i < t.rows.length; i++) if (String(t.rows[i][t.idx.id]).trim() === String(id).trim()) return rowDeal_(t, i);
  throw new Error('Deal ' + id + ' not found');
}
/** Client value → the same canonical form outVal_ gives (so changes can be compared). */
function normIn_(k, v) {
  const type = FT[k];
  if (v === '' || v === null || v === undefined) return '';
  if (type === 'num') { const n = Number(String(v).replace(/[^0-9.\-]/g, '')); return isNaN(n) || String(v).trim() === '' ? '' : n; }
  if (type === 'date') { const s = String(v).trim(); if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) throw new Error(LABEL[k] + ': use a date'); return s; }
  if (type === 'month') { const s = String(v).trim(); if (!/^\d{4}-\d{2}$/.test(s)) throw new Error(LABEL[k] + ': use a month'); return s; }
  if (type === 'phone') return String(v).replace(/[^\d+ \/,-]/g, '').trim().slice(0, 40);
  return String(v).replace(/\r/g, '').trim().slice(0, LONG_FIELDS.indexOf(k) >= 0 ? 2000 : 300);
}
function inVal_(k, v) {
  const type = FT[k];
  if (v === '' || v === null || v === undefined) return '';
  if (type === 'date') return /^\d{4}-\d{2}-\d{2}$/.test(String(v)) ? Utilities.parseDate(String(v), CFG.TZ, 'yyyy-MM-dd') : '';
  if (type === 'month') return /^\d{4}-\d{2}$/.test(String(v)) ? Utilities.parseDate(String(v) + '-01', CFG.TZ, 'yyyy-MM-dd') : '';
  if (type === 'dt') { const d = v instanceof Date ? v : new Date(v); return isNaN(d.getTime()) ? '' : d; }
  if (type === 'phone') return "'" + String(v);
  if (type === 'num') { const n = Number(v); return isNaN(n) ? '' : n; }
  return clean_(v, LONG_FIELDS.indexOf(k) >= 0 ? 2000 : 300);
}
function writeDeal_(t, d) {
  const isNew = !d._row;
  const row = isNew ? new Array(t.lastCol).fill('') : t.sh.getRange(d._row, 1, 1, t.lastCol).getValues()[0];
  F.forEach(f => { const c = t.idx[f[0]]; if (c >= 0) row[c] = inVal_(f[0], d[f[0]]); });
  if (isNew) d._row = Math.max(t.sh.getLastRow(), 1) + 1;
  t.sh.getRange(d._row, 1, 1, t.lastCol).setValues([row]);
  if (isNew) F.forEach(f => {
    const c = t.idx[f[0]], nf = NUM_FORMAT[f[2]] || (f[0] === 'amount' || f[0] === 'weighted' ? '#,##0' : '');
    if (c >= 0 && nf) t.sh.getRange(d._row, c + 1).setNumberFormat(nf);
  });
}
/** Next running number. Never re-uses the number of a deleted deal (the last one given out is kept in LAST_OPP_NO). */
function nextId_(t) {
  const p = PropertiesService.getScriptProperties();
  let max = Number(p.getProperty('LAST_OPP_NO') || 0);
  t.rows.forEach(r => { const m = String(r[t.idx.id]).match(/(\d+)\s*$/); if (m) max = Math.max(max, Number(m[1])); });
  p.setProperty('LAST_OPP_NO', String(max + 1));
  return 'OPP-' + String(max + 1).padStart(4, '0');
}
function strip_(d) { const o = Object.assign({}, d); delete o._row; return o; }

// ===================== DERIVED VALUES (same rules as the app) =====================
function qualityFor_(d) {
  if (LIVE.indexOf(d.status) < 0) return '';
  return (!d.exec || !(Number(d.amount) > 0) || !d.stage || d.prob === '' || !d.closeDate) ? 'UPDATE REQUIRED' : 'FORECAST READY';
}
function flagFor_(d, today, stale, now) {
  if (LIVE.indexOf(d.status) < 0) return '';
  if (d.nextDate && d.nextDate < today) return 'ACTION OVERDUE';
  if (PIPE.indexOf(d.status) < 0) return 'ON HOLD';
  if (d.closeDate && d.closeDate < today) return 'CLOSE DATE PASSED';
  if (!d.nextDate) return 'NO NEXT ACTION';
  if (!d.lastUpdate || (now - new Date(d.lastUpdate).getTime()) > stale * 864e5) return 'NOT UPDATED';
  return 'ON TRACK';
}
function derive_(d, st) {
  st = st || settings_();
  d.weighted = Number(d.amount) > 0 && d.prob !== '' ? Math.round(Number(d.amount) * Number(d.prob) / 100) : '';
  if (!d.fMonth && d.closeDate) d.fMonth = String(d.closeDate).slice(0, 7);
  d.quality = qualityFor_(d);
  d.flag = flagFor_(d, day_(), staleDays_(st), Date.now());
  return d;
}

// ===================== PERMISSIONS =====================
// Sales Lead: sees and changes everything. Sales Executive: own deals. Management: sees everything, comments only.
function canSee_(u, d) { return u.role === 'lead' || u.role === 'viewer' || eq_(d.exec, u.name); }
function canEdit_(u, d) { return u.role === 'lead' || (u.role === 'member' && eq_(d.exec, u.name)); }
function dealsFor_(user) {
  const all = readDeals_();
  const out = { deals: all.filter(d => canSee_(user, d)), now: new Date().toISOString() };
  // executives get a short list of everyone else's deals, only to warn about duplicate customers
  if (user.role === 'member') out.others = all.filter(d => !canSee_(user, d)).map(d => ({ id: d.id, customer: d.customer, exec: d.exec, status: d.status }));
  return out;
}

// ===================== BOOT =====================
function boot_(user) {
  const st = settings_();
  const staff = staffRows_().filter(s => s.active).map(s => ({ name: s.name, role: s.role, roleLabel: s.roleLabel, wa: s.wa }));
  return Object.assign({
    me: user, staff: staff, lists: lists_(),
    settings: { staleDays: staleDays_(st), weeklyDay: String(st['Weekly update day'] || 'Monday') },
    version: BACKEND_VERSION
  }, dealsFor_(user));
}

// ===================== CREATE =====================
const EDIT_FIELDS = ['quoteNo', 'customer', 'exec', 'product', 'category', 'kw', 'amount', 'stage', 'prob', 'finance', 'grid', 'elecAcc', 'roof', 'prospect',
  'closeDate', 'fMonth', 'status', 'nextAction', 'nextDate', 'contact', 'mobile', 'email', 'location', 'source', 'inquiryDate', 'hotlineRef', 'lostReason', 'notes'];

function checkDeal_(d, L) {
  if (!d.customer) throw new Error('Enter the customer / opportunity name');
  if (!d.product) throw new Error('Choose the product / solution');
  if (!d.stage) throw new Error('Choose the sales stage');
  if (L.Status.indexOf(d.status) < 0) throw new Error('Choose a status');
  if (d.prob !== '' && (d.prob < 0 || d.prob > 100)) throw new Error('Probability must be 0 to 100 %');
  if (d.amount !== '' && d.amount < 0) throw new Error('Forecast amount can\'t be negative');
  if (d.email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(d.email)) throw new Error('Email address looks wrong');
}
function sellers_() { return staffRows_().filter(s => s.active && s.role !== 'viewer'); }

function createDeal_(user, x) {
  if (user.role === 'viewer') throw new Error('Management view can\'t add deals');
  const L = lists_(), t = table_(), st = settings_();
  const d = {};
  F.forEach(f => { d[f[0]] = ''; });
  EDIT_FIELDS.forEach(k => { if (x[k] !== undefined) d[k] = normIn_(k, x[k]); });
  if (!d.status) d.status = 'Open';
  if (user.role !== 'lead' || !d.exec) d.exec = user.name;
  const seller = sellers_().find(s => eq_(s.name, d.exec));
  if (!seller) throw new Error('"' + d.exec + '" is not an active sales person');
  d.exec = seller.name;
  if (d.prob === '' && L.probs[d.stage] !== undefined) d.prob = L.probs[d.stage];
  checkDeal_(d, L);
  if (!d.inquiryDate) d.inquiryDate = day_();
  if (DONE.indexOf(d.status) >= 0) d.closedDate = day_();
  const now = new Date();
  d.id = nextId_(t);
  d.createdAt = now.toISOString(); d.createdBy = user.name; d.updatedBy = user.name; d.lastUpdate = now.toISOString();
  derive_(d, st);
  writeDeal_(t, d);
  log_(d.id, user.name, 'Created', [d.customer, d.product, d.kw ? d.kw + ' kW' : '', money_(d.amount), d.stage, d.status, 'Executive: ' + d.exec].filter(Boolean).join(' · '));
  if (!eq_(d.exec, user.name)) {
    notify_([d.exec], '📌 New deal for you — ' + d.id, d.customer + '\n' + d.product + (d.amount ? ' · ' + money_(d.amount) : '') + '\nAdded by ' + user.name + (d.nextAction ? '\nNext: ' + d.nextAction : ''),
      { ref: d.id, prio: 4, email: true, deal: d });
  }
  const leads = leadNames_().filter(n => !eq_(n, user.name));
  if (leads.length && user.role === 'member') {
    notify_(leads, '🆕 New inquiry — ' + d.customer, user.name + ' · ' + d.product + (d.kw ? ' · ' + d.kw + ' kW' : '') + (d.amount ? ' · ' + mn_(d.amount) : '') + ' · ' + d.stage, { ref: d.id, prio: 3 });
  }
  return { deal: strip_(d) };
}

// ===================== UPDATE =====================
function show_(k, v) {
  if (v === '' || v === null || v === undefined) return '—';
  if (k === 'amount') return money_(v);
  if (k === 'prob') return v + '%';
  if (FT[k] === 'date') return dayTxt_(v);
  if (FT[k] === 'month') return monthTxt_(v);
  return String(v);
}
function updateDeal_(user, id, ch, comment, reviewed) {
  const t = table_(), L = lists_(), st = settings_();
  const d = findDeal_(t, id);
  if (!canSee_(user, d)) throw new Error('This deal belongs to ' + d.exec);
  const before = Object.assign({}, d);
  const keys = Object.keys(ch || {}).filter(k => EDIT_FIELDS.indexOf(k) >= 0);
  comment = String(comment || '').trim().slice(0, 2000);
  const diffs = [];
  keys.forEach(k => {
    const nv = normIn_(k, ch[k]);
    if (String(nv) !== String(d[k] === undefined ? '' : d[k])) { diffs.push(LABEL[k] + ': ' + show_(k, d[k]) + ' → ' + show_(k, nv)); d[k] = nv; }
  });
  if ((diffs.length || reviewed) && !canEdit_(user, before)) throw new Error('Only ' + before.exec + ' and the Sales Lead can change this deal');
  if (!eq_(d.exec, before.exec)) {
    if (user.role !== 'lead') throw new Error('Only the Sales Lead can move a deal to another person');
    const seller = sellers_().find(s => eq_(s.name, d.exec));
    if (!seller) throw new Error('"' + d.exec + '" is not an active sales person');
    d.exec = seller.name;
  }
  if (!diffs.length && !comment && !reviewed) throw new Error('Nothing changed');
  checkDeal_(d, L);
  if (d.status !== before.status) {
    if (DONE.indexOf(d.status) >= 0) d.closedDate = day_();
    else d.closedDate = '';
  }
  const now = new Date();
  const ownerAction = eq_(user.name, d.exec);
  if (diffs.length || reviewed || (comment && ownerAction)) d.lastUpdate = now.toISOString();   // a comment from someone else doesn't count as the executive's update
  if (diffs.length) d.updatedBy = user.name;
  derive_(d, st);
  writeDeal_(t, d);
  if (diffs.length) log_(id, user.name, eq_(d.exec, before.exec) ? 'Updated' : 'Re-assigned', diffs.join('\n') + (comment ? '\nComment: ' + comment : ''));
  else if (reviewed) log_(id, user.name, 'Reviewed — no change', comment);
  else log_(id, user.name, 'Comment', comment);

  // ---- notifications
  const what = diffs.length ? diffs.join('\n') + (comment ? '\n“' + comment + '”' : '') : (comment ? '“' + comment + '”' : 'Reviewed');
  if (!eq_(d.exec, before.exec)) {
    notify_([d.exec], '📌 Deal moved to you — ' + id, d.customer + '\nFrom ' + before.exec + ' by ' + user.name + (comment ? '\n“' + comment + '”' : '') + (d.nextAction ? '\nNext: ' + d.nextAction : ''),
      { ref: id, prio: 4, email: true, deal: d });
    if (!eq_(before.exec, user.name)) notify_([before.exec], 'Deal moved — ' + id, d.customer + ' is now with ' + d.exec, { ref: id, prio: 3 });
  } else if (!ownerAction && (diffs.length || comment)) {
    notify_([d.exec], user.name + (diffs.length ? ' changed ' : ' commented on ') + id, d.customer + '\n' + what, { ref: id, prio: 4 });
  }
  if (d.status !== before.status && ['Won', 'Lost', 'Committed'].indexOf(d.status) >= 0) {
    const leads = leadNames_().filter(n => !eq_(n, user.name));
    const icon = { Won: '🎉', Lost: '✖', Committed: '✅' }[d.status];
    notify_(leads, icon + ' ' + d.status + ' — ' + d.customer, d.exec + ' · ' + d.product + (d.amount ? ' · ' + mn_(d.amount) : '') + (d.lostReason && d.status === 'Lost' ? '\nReason: ' + d.lostReason : '') + (comment ? '\n“' + comment + '”' : ''),
      { ref: id, prio: d.status === 'Won' ? 4 : 3, email: d.status === 'Won', deal: d });
  }
  return { deal: strip_(d) };
}

function removeDeal_(user, id) {
  if (user.role !== 'lead') throw new Error('Only the Sales Lead can delete a deal');
  const t = table_();
  const d = findDeal_(t, id);
  t.sh.deleteRow(d._row);
  log_(id, user.name, 'Deleted', 'Copy of the deleted row: ' + JSON.stringify(strip_(d)));
  return { id: id };
}

// ===================== LOG =====================
function log_(id, by, action, detail) {
  sh_(SHEET.log).appendRow([new Date(), id, by, action, clean_(detail, 5000)]);
}
function readLog_(user, id) {
  const t = table_();
  const d = findDeal_(t, id);
  if (!canSee_(user, d)) throw new Error('This deal belongs to ' + d.exec);
  const v = sh_(SHEET.log).getDataRange().getValues();
  const out = [];
  for (let i = v.length - 1; i >= 1; i--) if (String(v[i][1]) === String(id)) out.push({ time: v[i][0] instanceof Date ? v[i][0].toISOString() : String(v[i][0]), by: v[i][2], action: v[i][3], detail: v[i][4] });
  return out;
}

// ===================== NOTIFICATIONS =====================
/** Phone notification (Firebase) to each name's phones; email too when o.email. o = {ref, prio, email, deal, tag} */
function notify_(names, title, body, o) {
  o = o || {};
  const staff = staffRows_().filter(x => x.active);
  const want = {};
  names.forEach(n => { const s = staff.find(x => eq_(x.name, n)); if (s) want[s.name.toLowerCase()] = s; });
  const people = Object.keys(want).map(k => want[k]);
  if (!people.length) return 0;
  let sent = 0;
  try {
    if (pushReady_()) {
      const devs = deviceRows_().filter(d => want[d.name.toLowerCase()]);
      if (devs.length) sent = fcmSend_(devs, { title: title, body: body, ref: o.ref || '', prio: o.prio || 3, tag: o.tag || o.ref || '' });
    }
  } catch (e) { console.warn('app notification failed: ' + e); }
  if (o.email) {
    const link = appUrl_() + (o.ref ? '#' + o.ref : '');
    people.forEach(s => { if (s.email) email_(s.email, title, body, link, o.deal); });
  }
  return sent;
}
function email_(to, subject, body, link, d) {
  try {
    let rows = '';
    if (d) {
      [['Opportunity', d.id], ['Customer', d.customer], ['Contact', [d.contact, d.mobile].filter(Boolean).join(' · ')], ['Product', [d.product, d.kw ? d.kw + ' kW' : ''].filter(Boolean).join(' · ')],
       ['Forecast amount', money_(d.amount)], ['Stage', d.stage + (d.prob !== '' ? ' (' + d.prob + '%)' : '')], ['Status', d.status], ['Expected close', dayTxt_(d.closeDate)],
       ['Next action', [d.nextAction, dayTxt_(d.nextDate)].filter(Boolean).join(' — ')], ['Sales executive', d.exec]]
        .forEach(r => { if (r[1]) rows += '<tr><td style="padding:4px 10px 4px 0;color:#667085;vertical-align:top">' + r[0] + '</td><td style="padding:4px 0">' + esc_(r[1]) + '</td></tr>'; });
    }
    const html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#101828">' +
      '<p>' + esc_(body).replace(/\n/g, '<br>') + '</p>' + (rows ? '<table style="border-collapse:collapse;font-size:14px">' + rows + '</table>' : '') +
      '<p><a href="' + link + '" style="background:#039949;color:#fff;padding:9px 16px;border-radius:6px;text-decoration:none;display:inline-block">Open in ' + CFG.APP_NAME + '</a></p>' +
      '<p style="color:#98a2b3;font-size:11px">© Regen Renewables (Pvt) Ltd. Confidential — this message and its contents are intended for internal use only.</p></div>';
    MailApp.sendEmail({ to: to, subject: subject, body: body + '\n\n' + link, htmlBody: html, name: CFG.APP_NAME });
  } catch (e) { console.warn('email failed: ' + e); }
}

// ===================== EVERY HOUR =====================
function tick() {
  withLock_(refreshFlags_);
  try { maybeDailySummary_(); } catch (e) { console.warn('summary failed: ' + e); }
}

/** Keeps Weighted Forecast, Forecast Month, Data Quality and Follow-up Flag right, also after edits made straight in the sheet. */
function refreshFlags_() {
  const t = table_();
  if (!t.rows.length) return;
  const st = settings_();
  const keys = ['weighted', 'fMonth', 'quality', 'flag'];
  const cols = keys.map(k => t.idx[k]);
  if (cols.some(c => c < 0)) return;
  const vals = cols.map(c => t.rows.map(r => [r[c]]));
  const dirty = keys.map(() => false);
  for (let i = 0; i < t.rows.length; i++) {
    if (!String(t.rows[i][t.idx.id]).trim()) continue;
    const d = rowDeal_(t, i);
    const had = keys.map(k => d[k]);
    derive_(d, st);
    keys.forEach((k, n) => { if (String(had[n]) !== String(d[k])) { vals[n][i][0] = inVal_(k, d[k]); dirty[n] = true; } });
  }
  cols.forEach((c, n) => { if (dirty[n]) t.sh.getRange(2, c + 1, t.rows.length, 1).setValues(vals[n]); });
}

// ===================== MORNING SUMMARY =====================
function maybeDailySummary_() {
  const st = settings_();
  const now = new Date();
  const hour = Number(Utilities.formatDate(now, CFG.TZ, 'H'));
  const dow = Utilities.formatDate(now, CFG.TZ, 'u'); // 7 = Sunday
  const p = PropertiesService.getScriptProperties();
  if (dow === '7' || hour < Number(st['Daily summary hour'] || 8) || p.getProperty('SUMMARY_DAY') === day_(now)) return;
  p.setProperty('SUMMARY_DAY', day_(now));
  dailySummary();
}

function figures_(deals) {
  const pipe = deals.filter(d => PIPE.indexOf(d.status) >= 0);
  const sum = (list, k) => list.reduce((a, d) => a + (Number(d[k]) || 0), 0);
  return {
    open: pipe.length, pipeline: sum(pipe, 'amount'), weighted: sum(pipe, 'weighted'),
    committed: sum(deals.filter(d => d.status === 'Committed'), 'amount'),
    hold: deals.filter(d => d.status === 'On Hold').length,
    overdue: deals.filter(d => d.flag === 'ACTION OVERDUE'),
    stale: deals.filter(d => d.flag === 'NOT UPDATED' || d.flag === 'NO NEXT ACTION' || d.flag === 'CLOSE DATE PASSED'),
    dueToday: deals.filter(d => LIVE.indexOf(d.status) >= 0 && d.nextDate === day_()),
    quality: deals.filter(d => d.quality === 'UPDATE REQUIRED')
  };
}

/** Morning summary (not Sunday): each executive gets their own count; Sales Lead gets the team summary by email + phone;
 *  on the weekly update day executives are emailed their list and Management gets the weekly summary. */
function dailySummary() {
  const st = settings_();
  const deals = readDeals_().map(d => derive_(d, st));
  const today = day_();
  const weekly = Utilities.formatDate(new Date(), CFG.TZ, 'EEEE').toLowerCase() === String(st['Weekly update day'] || 'Monday').trim().toLowerCase();
  const staff = staffRows_().filter(s => s.active);
  const line = d => esc_(d.id) + ' · <b>' + esc_(d.customer) + '</b> · ' + esc_(d.exec) + (d.amount ? ' · ' + esc_(mn_(d.amount)) : '') + ' · ' + esc_(d.stage) +
    (d.nextAction ? ' · next: ' + esc_(d.nextAction) : '') + (d.nextDate ? ' (' + esc_(dayTxt_(d.nextDate)) + ')' : '');
  const block = (title, list) => list.length ? '<h3 style="margin:16px 0 6px;font-size:15px">' + title + ' (' + list.length + ')</h3><ul style="margin:0;padding-left:18px">' +
    list.slice(0, 40).map(d => '<li>' + line(d) + '</li>').join('') + (list.length > 40 ? '<li>… and ' + (list.length - 40) + ' more</li>' : '') + '</ul>' : '';
  const foot = '<p><a href="' + appUrl_() + '">Open ' + CFG.APP_NAME + '</a></p><p style="color:#98a2b3;font-size:11px">© Regen Renewables (Pvt) Ltd. Confidential — internal use only.</p></div>';
  const send = (s, subject, html) => { if (s.email) { try { MailApp.sendEmail({ to: s.email, subject: subject, htmlBody: html, body: subject, name: CFG.APP_NAME }); } catch (e) { console.warn(e); } } };

  // ---- each executive (and a lead who owns deals)
  staff.filter(s => s.role !== 'viewer').forEach(s => {
    const mine = deals.filter(d => eq_(d.exec, s.name));
    if (!mine.length) return;
    const f = figures_(mine);
    const parts = [];
    if (f.dueToday.length) parts.push(f.dueToday.length + ' action' + (f.dueToday.length === 1 ? '' : 's') + ' due today');
    if (f.overdue.length) parts.push(f.overdue.length + ' overdue');
    if (f.stale.length) parts.push(f.stale.length + ' to update');
    if (parts.length) notify_([s.name], (weekly ? '📋 Weekly update — ' : 'Good morning ') + s.name.split(' ')[0], 'You have ' + parts.join(', ') + '.', { prio: f.overdue.length ? 4 : 3, tag: 'morning' });
    if (weekly && (f.overdue.length || f.stale.length || f.quality.length)) {
      send(s, 'Weekly deal update — ' + (f.overdue.length + f.stale.length) + ' deals need you', '<div style="font-family:Arial,sans-serif;font-size:14px;color:#101828">' +
        '<h2 style="margin:0 0 8px">Your deals — ' + Utilities.formatDate(new Date(), CFG.TZ, 'EEE d MMM yyyy') + '</h2>' +
        '<p>Please update the stage, probability, expected close and next action of these deals today.</p>' +
        block('Next action overdue', f.overdue) + block('Not updated / no next action / close date passed', f.stale) + block('Missing amount, probability or close date', f.quality) + foot);
    }
  });

  // ---- Sales Lead (daily) and Management (weekly)
  const T = figures_(deals);
  const won7 = deals.filter(d => d.status === 'Won' && d.closedDate && d.closedDate > day_(new Date(Date.now() - 7 * 864e5)));
  const lost7 = deals.filter(d => d.status === 'Lost' && d.closedDate && d.closedDate > day_(new Date(Date.now() - 7 * 864e5)));
  const month = today.slice(0, 7);
  const thisMonth = deals.filter(d => PIPE.indexOf(d.status) >= 0 && (d.fMonth || String(d.closeDate).slice(0, 7)) === month);
  const sellers = staff.filter(s => s.role !== 'viewer').map(s => s.name);
  const rowsHtml = sellers.map(n => { const f = figures_(deals.filter(d => eq_(d.exec, n))); return [n, f.open, mn_(f.pipeline), mn_(f.weighted), f.overdue.length, f.stale.length]; })
    .filter(r => r[1] || r[4] || r[5])
    .map(r => '<tr>' + r.map((c, i) => '<td style="padding:5px 10px;border-bottom:1px solid #eaecf0;' + (i ? 'text-align:right' : '') + (i === 4 && c ? ';color:#d92d20;font-weight:bold' : '') + '">' + esc_(c) + '</td>').join('') + '</tr>').join('');
  const html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#101828">' +
    '<h2 style="margin:0 0 8px">Sales forecast — ' + Utilities.formatDate(new Date(), CFG.TZ, 'EEE d MMM yyyy') + '</h2>' +
    '<p>Open deals: <b>' + T.open + '</b> · Pipeline: <b>' + mn_(T.pipeline) + '</b> · Weighted forecast: <b>' + mn_(T.weighted) + '</b> · Committed: <b>' + mn_(T.committed) + '</b><br>' +
    'Next action overdue: <b style="color:#d92d20">' + T.overdue.length + '</b> · Need an update: <b>' + T.stale.length + '</b> · On hold: <b>' + T.hold + '</b></p>' +
    '<table style="border-collapse:collapse;font-size:13px"><tr style="background:#1f4e78;color:#fff"><th style="padding:6px 10px;text-align:left">Sales executive</th><th style="padding:6px 10px">Open</th><th style="padding:6px 10px">Pipeline</th><th style="padding:6px 10px">Weighted</th><th style="padding:6px 10px">Overdue</th><th style="padding:6px 10px">To update</th></tr>' + rowsHtml + '</table>' +
    block('Won in the last 7 days', won7) + block('Lost in the last 7 days', lost7) + block('Expected to close this month', thisMonth) + block('Next action overdue', T.overdue) + foot;
  const subject = 'Sales forecast — ' + mn_(T.weighted) + ' weighted, ' + T.overdue.length + ' overdue actions';
  staff.filter(s => s.role === 'lead' || (weekly && s.role === 'viewer')).forEach(s => {
    send(s, (s.role === 'viewer' ? 'Weekly ' : '') + subject, html);
    notify_([s.name], '☀ Sales summary', T.open + ' open · ' + mn_(T.weighted) + ' weighted · ' + T.overdue.length + ' overdue · ' + T.stale.length + ' to update', { prio: 3, tag: 'summary' });
  });
}

// ===================== PHONE NOTIFICATIONS (Firebase Cloud Messaging) =====================
// Script properties (Project Settings > Script properties):
//   FCM_CONFIG           firebaseConfig of the "Regen Sales Forecast" Web app in Firebase (NOT the Hotline / Design Jobs Web app)
//   FCM_VAPID            Cloud Messaging > Web Push certificates > Key pair (same key as the other apps is fine)
//   FCM_SERVICE_ACCOUNT  the whole JSON from Service accounts > Generate new private key (same file as the other apps is fine)
function pushReady_() {
  const p = PropertiesService.getScriptProperties();
  return !!(p.getProperty('FCM_CONFIG') && p.getProperty('FCM_VAPID') && p.getProperty('FCM_SERVICE_ACCOUNT'));
}
function fcmWebConfig_() {
  const raw = String(PropertiesService.getScriptProperties().getProperty('FCM_CONFIG') || '');
  let o = {};
  try { o = JSON.parse(raw); } catch (e) { raw.replace(/(\w+)\s*:\s*["']([^"']+)["']/g, (m, k, v) => { o[k] = v; return m; }); }
  return { apiKey: o.apiKey, authDomain: o.authDomain, projectId: o.projectId, messagingSenderId: o.messagingSenderId, appId: o.appId };
}
function deviceSheet_() {
  const ss = book_();
  return ss.getSheetByName(SHEET.devices) || ensureSheet_(ss, SHEET.devices, DEVICE_HEADERS);
}
function deviceRows_() {
  const sh = book_().getSheetByName(SHEET.devices);
  if (!sh) return [];
  const v = sh.getDataRange().getValues(), out = [];
  for (let i = 1; i < v.length; i++) if (v[i][1]) out.push({ row: i + 1, name: String(v[i][0] || '').trim(), token: String(v[i][1]), updated: v[i][2], device: String(v[i][3] || '') });
  return out;
}
function pushConfig_(user) {
  const ready = pushReady_();
  return { ready: ready, config: ready ? fcmWebConfig_() : null,
    vapid: ready ? String(PropertiesService.getScriptProperties().getProperty('FCM_VAPID')).trim() : null,
    devices: deviceRows_().filter(d => d.name.toLowerCase() === user.name.toLowerCase()).length };
}
function pushRegister_(user, token, device) {
  token = String(token || '').trim();
  if (token.length < 20 || token.length > 4096) throw new Error('Invalid notification token');
  const sh = deviceSheet_(), rows = deviceRows_(), now = new Date(), dev = clean_(device, 120);
  const hit = rows.find(d => d.token === token);
  if (hit) sh.getRange(hit.row, 1, 1, 4).setValues([[user.name, token, now, dev]]);
  else sh.appendRow([user.name, token, now, dev]);
  const mine = deviceRows_().filter(d => d.name.toLowerCase() === user.name.toLowerCase())
    .sort((a, b) => new Date(b.updated) - new Date(a.updated));
  mine.slice(MAX_DEVICES_PER_PERSON).map(d => d.row).sort((a, b) => b - a).forEach(r => sh.deleteRow(r));
  return pushConfig_(user);
}
function pushUnregister_(user, token) {
  removeTokens_([String(token || '')]);
  return pushConfig_(user);
}
function pushTest_(user) {
  if (!pushReady_()) throw new Error('Notifications are not set up on the server yet');
  const sent = notify_([user.name], 'Test notification ✅', CFG.APP_NAME + ' notifications are working on this phone.', { prio: 4, tag: 'test' });
  if (!sent) throw new Error('No phone received it — turn notifications on again on this phone');
  return { sent: sent };
}
function removeTokens_(tokens) {
  const sh = book_().getSheetByName(SHEET.devices);
  if (!sh || !tokens.length) return;
  deviceRows_().filter(d => tokens.indexOf(d.token) >= 0).map(d => d.row).sort((a, b) => b - a).forEach(r => sh.deleteRow(r));
}
/** Sends one data message per phone. Never throws to callers of notify_; returns how many phones accepted it. */
function fcmSend_(devs, d) {
  const sa = JSON.parse(PropertiesService.getScriptProperties().getProperty('FCM_SERVICE_ACCOUNT'));
  const at = fcmAccessToken_(sa);
  const url = 'https://fcm.googleapis.com/v1/projects/' + sa.project_id + '/messages:send';
  const data = { title: String(d.title).slice(0, 140), body: String(d.body).slice(0, 600), url: appUrl_() + (d.ref ? '#' + d.ref : ''),
    tag: String(d.tag || ''), prio: String(d.prio || 3), ref: String(d.ref || '') };
  const res = UrlFetchApp.fetchAll(devs.map(dev => ({
    url: url, method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + at },
    payload: JSON.stringify({ message: { token: dev.token, data: data, webpush: { headers: { Urgency: 'high', TTL: '172800' } } } })
  })));
  let ok = 0; const dead = [];
  res.forEach((r, i) => {
    const code = r.getResponseCode(), txt = r.getContentText();
    if (code === 200) ok++;
    else if (code === 404 || /UNREGISTERED|not a valid FCM registration token|registration-token-not-registered/i.test(txt)) dead.push(devs[i].token);
    else console.warn('FCM ' + code + ': ' + txt.slice(0, 300));
  });
  if (dead.length) removeTokens_(dead);
  return ok;
}
function fcmAccessToken_(sa) {
  const cache = CacheService.getScriptCache(), key = 'fcm_at_' + sa.client_email;
  const hit = cache.get(key);
  if (hit) return hit;
  const now = Math.floor(Date.now() / 1000);
  const enc = o => Utilities.base64EncodeWebSafe(Utilities.newBlob(JSON.stringify(o)).getBytes()).replace(/=+$/, '');
  const unsigned = enc({ alg: 'RS256', typ: 'JWT' }) + '.' + enc({ iss: sa.client_email, scope: 'https://www.googleapis.com/auth/firebase.messaging',
    aud: 'https://oauth2.googleapis.com/token', iat: now, exp: now + 3600 });
  const sig = Utilities.base64EncodeWebSafe(Utilities.computeRsaSha256Signature(unsigned, sa.private_key)).replace(/=+$/, '');
  const r = UrlFetchApp.fetch('https://oauth2.googleapis.com/token', { method: 'post', muteHttpExceptions: true,
    payload: { grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer', assertion: unsigned + '.' + sig } });
  if (r.getResponseCode() !== 200) throw new Error('Google sign-in for notifications failed: ' + r.getContentText().slice(0, 200));
  const token = JSON.parse(r.getContentText()).access_token;
  cache.put(key, token, 3300);
  return token;
}
/** Run from the editor: shows whether phone notifications are set up and who has them on. */
function pushStatus() {
  Logger.log('Phone notifications set up: ' + (pushReady_() ? 'YES' : 'NO — add FCM_CONFIG, FCM_VAPID and FCM_SERVICE_ACCOUNT in Script properties'));
  if (pushReady_()) {
    const sa = JSON.parse(PropertiesService.getScriptProperties().getProperty('FCM_SERVICE_ACCOUNT'));
    const cfg = fcmWebConfig_();
    Logger.log('Firebase project: ' + sa.project_id + ' · Web app id: ' + cfg.appId);
    if (cfg.projectId && cfg.projectId !== sa.project_id) Logger.log('WARNING: FCM_CONFIG is from project ' + cfg.projectId + ' but the service account is from ' + sa.project_id);
    fcmAccessToken_(sa);
    Logger.log('Google sign-in for notifications: OK');
  }
  const devs = deviceRows_();
  Logger.log('Phones registered: ' + devs.length);
  devs.forEach(d => Logger.log(' - ' + d.name + ' · ' + d.device));
}

// ===================== TEAM (Staff tab) — Sales Lead only =====================
function staffList_(user) {
  if (user.role !== 'lead') throw new Error('Only the Sales Lead can see the team list');
  const deals = readDeals_();
  return staffRows_().map(s => {
    const mine = deals.filter(d => eq_(d.exec, s.name));
    return { name: s.name, role: s.role, roleLabel: s.roleLabel, email: s.email, whatsapp: s.wa ? '0' + s.wa.slice(2) : '', active: s.active,
      deals: mine.length, open: mine.filter(d => PIPE.indexOf(d.status) >= 0).length, canEdit: s.name !== user.name };
  });
}
function staffSave_(user, m) {
  if (user.role !== 'lead') throw new Error('Only the Sales Lead can change team members');
  const name = String(m.name || '').replace(/\s+/g, ' ').trim();
  const role = ROLE_LABEL[m.role] ? m.role : 'member';
  const email = String(m.email || '').trim();
  const wa = String(m.whatsapp || '').replace(/[^\d+]/g, '');
  const active = m.active !== false;
  if (email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Email address looks wrong');
  if (wa && digits_(wa).length < 9) throw new Error('WhatsApp number looks wrong');
  const sh = sh_(SHEET.staff);
  const hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(x => String(x).trim());
  const col = k => { const c = hdr.indexOf(k); if (c < 0) throw new Error('Staff tab is missing the "' + k + '" column'); return c + 1; };
  const rows = staffRows_();
  const ex = rows.find(s => s.name.toLowerCase() === name.toLowerCase());
  let pin = null;
  if (m.isNew) {
    if (name.length < 2 || name.length > 40) throw new Error('Enter the person\'s name (2–40 letters)');
    if (ex) throw new Error('"' + ex.name + '" is already in the team list' + (ex.active ? '' : ' (switched off — open them and switch them on)'));
    pin = String(1000 + Math.floor(Math.random() * 9000));
    const row = new Array(hdr.length).fill('');
    row[col('Name') - 1] = clean_(name, 40); row[col('Role') - 1] = ROLE_LABEL[role];
    row[col('Email') - 1] = clean_(email, 120); row[col('WhatsApp') - 1] = wa ? "'" + wa : ''; row[col('PIN') - 1] = "'" + pin; row[col('Active') - 1] = 'Yes';
    sh.getRange(Math.max(sh.getLastRow(), 1) + 1, 1, 1, hdr.length).setValues([row]);
    log_('TEAM', user.name, 'Member added', name + ' · ' + ROLE_LABEL[role]);
    if (email) welcome_(email, name, pin, user);
  } else {
    if (!ex) throw new Error('"' + name + '" is not in the team list');
    if (ex.name === user.name && (!active || role !== user.role)) throw new Error('You can\'t switch off or change your own role');
    const before = [ex.roleLabel, ex.email, ex.wa, ex.active ? 'Yes' : 'No'].join(' | ');
    sh.getRange(ex.row, col('Role')).setValue(ROLE_LABEL[role]);
    sh.getRange(ex.row, col('Email')).setValue(clean_(email, 120));
    sh.getRange(ex.row, col('WhatsApp')).setValue(wa ? "'" + wa : '');
    sh.getRange(ex.row, col('Active')).setValue(active ? 'Yes' : 'No');
    log_('TEAM', user.name, 'Member updated', ex.name + ': ' + before + ' → ' + [ROLE_LABEL[role], email, waNumber_(wa), active ? 'Yes' : 'No'].join(' | '));
  }
  return { staff: staffList_(user), pin: pin, name: ex ? ex.name : name };
}
function staffPin_(user, name) {
  if (user.role !== 'lead') throw new Error('Only the Sales Lead can reset PINs');
  const s = staffRows_().find(x => x.name === name);
  if (!s) throw new Error('Not found');
  if (s.name === user.name) throw new Error('Use ☰ → Change PIN for your own PIN');
  const sh = sh_(SHEET.staff);
  const c = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(x => String(x).trim()).indexOf('PIN');
  const pin = String(1000 + Math.floor(Math.random() * 9000));
  sh.getRange(s.row, c + 1).setValue("'" + pin);
  log_('TEAM', user.name, 'PIN reset', name);
  if (s.email) welcome_(s.email, name, pin, user, true);
  return { pin: pin, name: name };
}
function welcome_(to, name, pin, by, reset) {
  const link = appUrl_();
  const subject = reset ? 'Your new ' + CFG.APP_NAME + ' PIN' : 'Welcome to ' + CFG.APP_NAME;
  const body = 'Hi ' + name + ',\n\n' + (reset ? by.name + ' reset your ' + CFG.APP_NAME + ' PIN.' : by.name + ' added you to ' + CFG.APP_NAME + ', the Regen sales inquiries and forecast tracker.') +
    '\n\nOpen: ' + link + '\nName: ' + name + '\nPIN: ' + pin + '\n\nInstall the app on your phone (Chrome ⋮ → Install app) and tap 🔔 to turn on notifications.';
  try {
    MailApp.sendEmail({ to: to, subject: subject, body: body, name: CFG.APP_NAME,
      htmlBody: '<div style="font-family:Arial,sans-serif;font-size:14px;color:#101828">' + esc_(body).replace(/\n/g, '<br>') +
        '<p style="color:#98a2b3;font-size:11px">© Regen Renewables (Pvt) Ltd. Confidential — internal use only.</p></div>' });
  } catch (e) { console.warn('welcome email failed: ' + e); }
}

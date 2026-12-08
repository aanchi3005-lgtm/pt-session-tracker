/**
 * PT Tracker – Google Sheet backend.
 *
 * Quick setup (about 5 minutes, done once by whoever sets it up):
 *   1. On the tracker website, tap "Copy the code". In a new Google Sheet open
 *      Extensions → Apps Script, paste over everything, and Save.
 *   2. Deploy → New deployment → Web app. Who has access: Anyone. Deploy, and allow access.
 *   3. Reload the sheet. Use the new "PT Tracker" menu → "Get trainer link",
 *      and send that link to the trainer. Opening it sets up their phone.
 *
 * Four tabs are used (they are made automatically):
 *   Clients  – one row per client
 *   Sessions – one row per client per training day
 *   Packages – one row per session package sold (sessions, price, dates)
 *   Payments – one row per payment received
 * The trainer can read them like any spreadsheet. Edit with care: the first two
 * columns (ID, Client ID / Link code) tie everything together.
 */

// Filled in automatically when the code is copied from the tracker website.
var SITE_URL = '';

var HEADERS = {
  Clients: ['ID', 'Link code', 'Name', 'Phone', 'Start date', 'Added on', 'Training days'],
  Sessions: ['ID', 'Client ID', 'Client name', 'Date', 'Status', 'Body parts',
    'Training type', 'Exercises (name | sets | reps | kg)', 'Body weight (kg)', 'Notes', 'Updated'],
  Packages: ['ID', 'Client ID', 'Client name', 'Sessions', 'Price (₹)', 'Start date', 'Valid until', 'Note', 'Added on'],
  Payments: ['ID', 'Client ID', 'Client name', 'Package ID', 'Date', 'Amount (₹)', 'Paid by', 'Note', 'Added on']
};
var STATUS_LABEL = { done: 'Done', missed: 'Missed', cancelled: 'Cancelled' };
var DAY_CODES = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'];
var PAY_METHODS = ['Cash', 'UPI', 'Card', 'Other'];

// true  = clients can add and change their own training days from their link.
// false = client links are view-only; only the trainer can change anything.
var CLIENTS_CAN_EDIT = true;

/** Adds the "PT Tracker" menu to the sheet. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('PT Tracker')
    .addItem('Get trainer link', 'showTrainerLink')
    .addSeparator()
    .addItem('Make a new trainer link (old one stops working)', 'newTrainerLinkMenu')
    .addToUi();
}

/** Creates the tabs and the trainer key if they don't exist yet. Safe to run again. */
function setup() {
  var ss = SpreadsheetApp.getActive();
  Object.keys(HEADERS).forEach(function (name) { ensureSheet_(ss, name, HEADERS[name]); });
  var props = PropertiesService.getScriptProperties();
  var key = props.getProperty('TRAINER_KEY');
  if (!key) {
    key = randomKey_(24);
    props.setProperty('TRAINER_KEY', key);
  }
  Logger.log('Setup done. Your trainer key is:  ' + key);
  return key;
}

/** Run this only if the trainer key has leaked. Every device must then open the new trainer link. */
function newTrainerKey() {
  var key = randomKey_(24);
  PropertiesService.getScriptProperties().setProperty('TRAINER_KEY', key);
  Logger.log('New trainer key:  ' + key);
  return key;
}

/** Menu: shows the one link that sets up the trainer's phone. */
function showTrainerLink() {
  var ui = SpreadsheetApp.getUi();
  var key = setup();
  var api = webAppUrl_();
  if (!api) {
    var answer = ui.prompt('One more step',
      'Publish first: in Apps Script click Deploy → New deployment → Web app, set "Who has access" to Anyone, and Deploy.\n\n' +
      'Then paste the Web app URL here (it ends in /exec):', ui.ButtonSet.OK_CANCEL);
    if (answer.getSelectedButton() !== ui.Button.OK) return;
    api = answer.getResponseText().trim();
    if (!/^https:\/\/script\.google\.com\/.+\/exec$/.test(api)) {
      ui.alert('That doesn\'t look like a Web app URL. It starts with https://script.google.com/ and ends with /exec. Please try again.');
      return;
    }
    PropertiesService.getScriptProperties().setProperty('WEB_APP_URL', api);
  }
  var link = (SITE_URL || '') + '#trainer=' + encodeURIComponent(key) + '&api=' + encodeURIComponent(api);
  ui.showModalDialog(HtmlService.createHtmlOutput(linkDialogHtml_(link, key, api)).setWidth(480).setHeight(SITE_URL ? 330 : 400), 'Trainer link');
}

function newTrainerLinkMenu() {
  var ui = SpreadsheetApp.getUi();
  var ok = ui.alert('Make a new trainer link?', 'The old trainer link stops working on every phone. You will need to send the new link again.', ui.ButtonSet.OK_CANCEL);
  if (ok !== ui.Button.OK) return;
  newTrainerKey();
  showTrainerLink();
}

// The deployed /exec address: saved when the web app is first used, or asked for once.
function webAppUrl_() {
  var saved = PropertiesService.getScriptProperties().getProperty('WEB_APP_URL');
  if (saved) return saved;
  var url = '';
  try { url = ScriptApp.getService().getUrl() || ''; } catch (e) {}
  return /\/exec$/.test(url) ? url : '';
}

function rememberWebAppUrl_() {
  try {
    var url = ScriptApp.getService().getUrl() || '';
    var props = PropertiesService.getScriptProperties();
    if (/\/exec$/.test(url) && props.getProperty('WEB_APP_URL') !== url) props.setProperty('WEB_APP_URL', url);
  } catch (e) {}
}

function linkDialogHtml_(link, key, api) {
  var esc = function (v) { return String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;'); };
  var wa = 'https://wa.me/?text=' + encodeURIComponent('Your PT Session Tracker link. Open it on your phone and add it to your home screen. Keep it private: ' + link);
  var body = SITE_URL
    ? '<p>Send this link to the trainer. Opening it on their phone sets everything up. <b>Keep it private</b>: it works like a password.</p>' +
      '<textarea id="l" readonly>' + esc(link) + '</textarea>' +
      '<div class="row"><a class="btn wa" href="' + esc(wa) + '" target="_blank">Send on WhatsApp</a>' +
      '<button class="btn" onclick="copy()">Copy link</button><span id="m"></span></div>'
    : '<p>On the tracker website, paste these two into <b>Settings</b> and tap Connect. (To get a one-tap link instead, copy the code again with the website\'s "Copy the code" button.)</p>' +
      '<label>Web app URL</label><textarea readonly>' + esc(api) + '</textarea>' +
      '<label>Trainer key</label><textarea readonly style="height:38px">' + esc(key) + '</textarea>';
  return '<style>body{font-family:Arial,sans-serif;font-size:14px;color:#1B1830;margin:0}p{margin:0 0 10px}' +
    'textarea{width:100%;box-sizing:border-box;height:84px;font-size:12px;padding:8px;border:1px solid #ccc;border-radius:8px;margin-bottom:10px}' +
    'label{font-weight:bold;font-size:12px}.row{display:flex;gap:8px;align-items:center}' +
    '.btn{font:inherit;font-weight:bold;padding:8px 14px;border-radius:8px;border:1px solid #ccc;background:#fff;cursor:pointer;text-decoration:none;color:#1B1830}' +
    '.wa{background:#1F9E55;border-color:#1F9E55;color:#fff}</style>' + body +
    '<script>function copy(){var t=document.getElementById("l");t.select();document.execCommand("copy");document.getElementById("m").textContent="Copied";}</script>';
}

function doGet() {
  rememberWebAppUrl_();
  return ContentService.createTextOutput('PT Tracker is published. Go back to your Google Sheet and use the PT Tracker menu → Get trainer link.');
}

function doPost(e) {
  var out;
  rememberWebAppUrl_();
  try {
    var req = JSON.parse(e.postData.contents);
    out = route_(req) || {};
    out.ok = true;
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function route_(req) {
  if (req.action === 'view') return viewClient_(String(req.token || ''));
  if (req.action === 'clientSaveSession' || req.action === 'clientDeleteSession') return clientEdit_(req);

  var key = PropertiesService.getScriptProperties().getProperty('TRAINER_KEY');
  if (!key) throw new Error('The Google Sheet is not set up yet. In the sheet, use the PT Tracker menu → Get trainer link.');
  if (String(req.key || '') !== key) throw new Error('Wrong trainer key.');

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    switch (req.action) {
      case 'ping': return {};
      case 'load': return { clients: readClients_(), sessions: readSessions_(), packages: readPackages_(), payments: readPayments_(), brand: getBrand_() };
      case 'saveBrand': return { brand: saveBrand_(req.brand) };
      case 'saveClient': return { client: saveClient_(req.client) };
      case 'deleteClient': deleteClient_(String(req.id)); return {};
      case 'saveSession': return { session: saveSession_(req.session) };
      case 'deleteSession': deleteRowById_('Sessions', String(req.id)); return {};
      case 'savePackage': return { package: savePackage_(req.package) };
      case 'deletePackage': deletePackage_(String(req.id)); return {};
      case 'savePayment': return { payment: savePayment_(req.payment) };
      case 'deletePayment': deleteRowById_('Payments', String(req.id)); return {};
      case 'import': return importAll_(req);
      default: throw new Error('Unknown action: ' + req.action);
    }
  } finally {
    lock.releaseLock();
  }
}

// ---------- Clients ----------

function readClients_() {
  return readRows_('Clients').map(function (r) {
    return { id: str_(r[0]), token: str_(r[1]), name: str_(r[2]), phone: str_(r[3]), start: dateStr_(r[4]), created: dateStr_(r[5]), days: cleanDays_(list_(r[6])) };
  }).filter(function (c) { return c.id; });
}

function clientRow_(c) {
  return [c.id, c.token, c.name, c.phone || '', c.start || '', c.created || '', cleanDays_(c.days).join(', ')];
}

function cleanDays_(days) {
  var list = Array.isArray(days) ? days : list_(days);
  return DAY_CODES.filter(function (d) { return list.indexOf(d) >= 0; });
}

function saveClient_(c) {
  if (!c || !c.id || !c.name) throw new Error('Client name is missing.');
  c = { id: str_(c.id), token: str_(c.token), name: str_(c.name).trim(), phone: str_(c.phone), start: str_(c.start), created: str_(c.created), days: cleanDays_(c.days) };
  upsertRow_('Clients', c.id, clientRow_(c));
  // Keep the readable client name in the other tabs up to date.
  ['Sessions', 'Packages', 'Payments'].forEach(function (tab) {
    var sh = sheet_(tab);
    var rows = readRows_(tab);
    for (var i = 0; i < rows.length; i++) {
      if (str_(rows[i][1]) === c.id && str_(rows[i][2]) !== c.name) writeRow_(sh, i + 2, [c.name], 3);
    }
  });
  return c;
}

function clientName_(id) {
  var name = '';
  readClients_().forEach(function (c) { if (c.id === id) name = c.name; });
  return name;
}

function deleteClient_(id) {
  ['Clients'].forEach(function (tab) { rewrite_(tab, readRows_(tab).filter(function (r) { return str_(r[0]) !== id; })); });
  ['Sessions', 'Packages', 'Payments'].forEach(function (tab) { rewrite_(tab, readRows_(tab).filter(function (r) { return str_(r[1]) !== id; })); });
}

function clientByToken_(token) {
  if (token.length < 16) throw new Error('This link is not complete. Ask your trainer to send it again.');
  var client = null;
  readClients_().forEach(function (c) { if (c.token === token) client = c; });
  if (!client) throw new Error('This link no longer works. Ask your trainer for a new one.');
  return client;
}

function viewClient_(token) {
  var client = clientByToken_(token);
  var own = function (x) { return x.clientId === client.id; };
  // Clients only see their own name, start date, sessions, packages and payments – never the phone number or other clients.
  return {
    client: { id: client.id, name: client.name, start: client.start },
    sessions: readSessions_().filter(own),
    packages: readPackages_().filter(own),
    payments: readPayments_().filter(own),
    canEdit: CLIENTS_CAN_EDIT,
    brand: getBrand_()
  };
}

// A client link can only change that client's own training days.
function clientEdit_(req) {
  if (!CLIENTS_CAN_EDIT) throw new Error('Only your trainer can make changes.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var client = clientByToken_(String(req.token || ''));
    var ownId = function (id) { return String(id).indexOf(client.id + '_') === 0; };
    if (req.action === 'clientDeleteSession') {
      if (!ownId(req.id)) throw new Error('Not allowed.');
      deleteRowById_('Sessions', String(req.id));
      return {};
    }
    var s = req.session || {};
    s.clientId = client.id;
    s.id = client.id + '_' + s.date;
    return { session: saveSession_(s) };
  } finally {
    lock.releaseLock();
  }
}

// ---------- Sessions ----------

function readSessions_() {
  return readRows_('Sessions').map(function (r) {
    return {
      id: str_(r[0]), clientId: str_(r[1]), date: dateStr_(r[3]),
      status: str_(r[4]).toLowerCase() || 'done',
      parts: list_(r[5]), types: list_(r[6]), exercises: parseExercises_(r[7]),
      bodyWeight: str_(r[8]), notes: str_(r[9]), updated: str_(r[10])
    };
  }).filter(function (s) { return s.id; });
}

function sessionRow_(s, clientName) {
  return [s.id, s.clientId, clientName || '', s.date, STATUS_LABEL[s.status] || 'Done',
    (s.parts || []).join(', '), (s.types || []).join(', '), formatExercises_(s.exercises),
    s.bodyWeight || '', s.notes || '', new Date().toISOString()];
}

function saveSession_(s) {
  if (!s || !s.id || !s.clientId || !isDate_(s.date)) throw new Error('Session details are incomplete.');
  var name = clientName_(s.clientId);
  if (!name) throw new Error('This client no longer exists. Reload the page.');
  upsertRow_('Sessions', String(s.id), sessionRow_(s, name));
  return s;
}

function formatExercises_(list) {
  return (list || []).filter(function (x) { return x && x.name; }).map(function (x) {
    var clean = function (v) { return str_(v).replace(/\|/g, '/').trim(); };
    return [clean(x.name), clean(x.sets), clean(x.reps), clean(x.weight)].join(' | ');
  }).join('\n');
}

function parseExercises_(text) {
  return str_(text).split('\n').map(function (line) {
    var p = line.split('|').map(function (v) { return v.trim(); });
    return { name: p[0] || '', sets: p[1] || '', reps: p[2] || '', weight: p[3] || '' };
  }).filter(function (x) { return x.name; });
}

// ---------- Packages and payments ----------

function readPackages_() {
  return readRows_('Packages').map(function (r) {
    return { id: str_(r[0]), clientId: str_(r[1]), sessions: num_(r[3]), price: num_(r[4]), start: dateStr_(r[5]), validUntil: dateStr_(r[6]), note: str_(r[7]), created: dateStr_(r[8]) };
  }).filter(function (p) { return p.id; });
}

function packageRow_(p, clientName) {
  return [p.id, p.clientId, clientName || '', String(p.sessions), String(p.price), p.start, p.validUntil || '', p.note || '', p.created || ''];
}

function cleanPackage_(p) {
  if (!p || !p.id || !p.clientId) throw new Error('Package details are incomplete.');
  var sessions = Math.round(num_(p.sessions));
  if (!(sessions >= 1 && sessions <= 500)) throw new Error('Number of sessions must be between 1 and 500.');
  var price = num_(p.price);
  if (!(price >= 0 && price <= 10000000)) throw new Error('Price must be 0 or more.');
  if (!isDate_(p.start)) throw new Error('Pick the package start date.');
  var valid = str_(p.validUntil);
  if (valid && (!isDate_(valid) || valid < p.start)) throw new Error('"Valid till" must be on or after the start date.');
  return { id: str_(p.id), clientId: str_(p.clientId), sessions: sessions, price: price, start: str_(p.start), validUntil: valid, note: str_(p.note).slice(0, 200), created: str_(p.created) };
}

function savePackage_(p) {
  p = cleanPackage_(p);
  var name = clientName_(p.clientId);
  if (!name) throw new Error('This client no longer exists. Reload the page.');
  upsertRow_('Packages', p.id, packageRow_(p, name));
  return p;
}

function deletePackage_(id) {
  deleteRowById_('Packages', id);
  rewrite_('Payments', readRows_('Payments').filter(function (r) { return str_(r[3]) !== id; }));
}

function readPayments_() {
  return readRows_('Payments').map(function (r) {
    return { id: str_(r[0]), clientId: str_(r[1]), packageId: str_(r[3]), date: dateStr_(r[4]), amount: num_(r[5]), method: str_(r[6]) || 'Other', note: str_(r[7]), created: dateStr_(r[8]) };
  }).filter(function (p) { return p.id; });
}

function paymentRow_(p, clientName) {
  return [p.id, p.clientId, clientName || '', p.packageId || '', p.date, String(p.amount), p.method, p.note || '', p.created || ''];
}

function cleanPayment_(p) {
  if (!p || !p.id || !p.clientId) throw new Error('Payment details are incomplete.');
  var amount = num_(p.amount);
  if (!(amount > 0 && amount <= 10000000)) throw new Error('Enter an amount above 0.');
  if (!isDate_(p.date)) throw new Error('Pick the payment date.');
  var method = PAY_METHODS.indexOf(str_(p.method)) >= 0 ? str_(p.method) : 'Other';
  return { id: str_(p.id), clientId: str_(p.clientId), packageId: str_(p.packageId), date: str_(p.date), amount: amount, method: method, note: str_(p.note).slice(0, 200), created: str_(p.created) };
}

function savePayment_(p) {
  p = cleanPayment_(p);
  var name = clientName_(p.clientId);
  if (!name) throw new Error('This client no longer exists. Reload the page.');
  if (p.packageId) {
    var pkg = null;
    readPackages_().forEach(function (x) { if (x.id === p.packageId) pkg = x; });
    if (!pkg || pkg.clientId !== p.clientId) throw new Error('That package does not belong to this client.');
  }
  upsertRow_('Payments', p.id, paymentRow_(p, name));
  return p;
}

// ---------- Gym details (name, trainer, colour, rules) ----------

function getBrand_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('BRAND') || '{}'); }
  catch (e) { return {}; }
}

function saveBrand_(b) {
  b = b || {};
  var clean = function (v) { return str_(v).trim().slice(0, 60); };
  var brand = { gym: clean(b.gym), trainer: clean(b.trainer), color: /^#[0-9a-fA-F]{6}$/.test(str_(b.color)) ? str_(b.color) : '', countMissed: b.countMissed === true };
  if (!brand.gym) throw new Error('Type your gym or studio name.');
  PropertiesService.getScriptProperties().setProperty('BRAND', JSON.stringify(brand));
  return brand;
}

// ---------- Bulk import (from a backup file or from "this phone only" mode) ----------

function importAll_(req) {
  var clients = req.clients || [], sessions = req.sessions || [], packages = req.packages || [], payments = req.payments || [];
  var cMap = {}, order = [];
  readClients_().forEach(function (c) { cMap[c.id] = c; order.push(c.id); });
  clients.forEach(function (c) {
    if (!c || !c.id || !c.name) return;
    if (!cMap[c.id]) order.push(c.id);
    cMap[c.id] = c;
  });
  var names = {};
  order.forEach(function (id) { names[id] = cMap[id].name; });

  var merge = function (existing, incoming, ok) {
    var map = {}, ids = [];
    existing.forEach(function (x) { map[x.id] = x; ids.push(x.id); });
    incoming.forEach(function (x) {
      if (!x || !x.id || !names[x.clientId] || !ok(x)) return;
      if (!map[x.id]) ids.push(x.id);
      map[x.id] = x;
    });
    return ids.map(function (id) { return map[id]; });
  };
  var tryClean = function (fn) { return function (x) { try { fn(x); return true; } catch (e) { return false; } }; };
  var sList = merge(readSessions_(), sessions, function (s) { return isDate_(s.date); });
  var pList = merge(readPackages_(), packages, tryClean(cleanPackage_)).map(cleanPackage_);
  var pIds = {};
  pList.forEach(function (p) { pIds[p.id] = true; });
  var payList = merge(readPayments_(), payments, tryClean(cleanPayment_)).map(cleanPayment_)
    .filter(function (p) { return !p.packageId || pIds[p.packageId]; });

  rewrite_('Clients', order.map(function (id) { return clientRow_(cMap[id]); }));
  rewrite_('Sessions', sList.map(function (s) { return sessionRow_(s, names[s.clientId]); }));
  rewrite_('Packages', pList.map(function (p) { return packageRow_(p, names[p.clientId]); }));
  rewrite_('Payments', payList.map(function (p) { return paymentRow_(p, names[p.clientId]); }));
  return { clients: order.length, sessions: sList.length, packages: pList.length, payments: payList.length };
}

// ---------- Sheet helpers ----------

function ensureSheet_(ss, name, headers) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);
  // Store everything as plain text so dates and phone numbers are not changed by Sheets.
  sh.getRange(1, 1, sh.getMaxRows(), headers.length).setNumberFormat('@');
  return sh;
}

// Gets a tab, making it (or adding new columns' headings) if this sheet was set up by an older version.
function sheet_(name) {
  var ss = SpreadsheetApp.getActive();
  var headers = HEADERS[name];
  var sh = ss.getSheetByName(name);
  if (!sh) return ensureSheet_(ss, name, headers);
  if (str_(sh.getRange(1, headers.length, 1, 1).getValues()[0][0]) !== headers[headers.length - 1]) ensureSheet_(ss, name, headers);
  return sh;
}

function readRows_(name) {
  var sh = sheet_(name);
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, HEADERS[name].length).getValues();
}

function upsertRow_(name, id, values) {
  var sh = sheet_(name);
  var last = sh.getLastRow();
  var row = last + 1;
  if (last >= 2) {
    var ids = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      if (str_(ids[i][0]) === id) { row = i + 2; break; }
    }
  }
  writeRow_(sh, row, values, 1);
}

function deleteRowById_(name, id) {
  var sh = sheet_(name);
  var last = sh.getLastRow();
  if (last < 2) return;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = ids.length - 1; i >= 0; i--) {
    if (str_(ids[i][0]) === id) sh.deleteRow(i + 2);
  }
}

function writeRow_(sh, row, values, col) {
  var range = sh.getRange(row, col, 1, values.length);
  range.setNumberFormat('@');
  range.setValues([values.map(safe_)]);
}

function rewrite_(name, rows) {
  var sh = sheet_(name);
  var width = HEADERS[name].length;
  var last = sh.getLastRow();
  if (last >= 2) sh.getRange(2, 1, last - 1, width).clearContent();
  if (!rows.length) return;
  var range = sh.getRange(2, 1, rows.length, width);
  range.setNumberFormat('@');
  range.setValues(rows.map(function (r) { return r.map(safe_); }));
}

// Text that starts with "=" would become a formula; keep it as plain text.
function safe_(v) {
  v = v == null ? '' : String(v);
  return /^[=+@]/.test(v) ? "'" + v : v;
}

function str_(v) {
  if (v == null) return '';
  if (v instanceof Date) return dateStr_(v);
  return String(v);
}

function num_(v) {
  var n = Number(String(v == null ? '' : v).replace(/[,₹\s]/g, ''));
  return isFinite(n) ? n : 0;
}

function isDate_(v) {
  return /^\d{4}-\d{2}-\d{2}$/.test(String(v || ''));
}

function dateStr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return v == null ? '' : String(v);
}

function list_(v) {
  return str_(v).split(',').map(function (x) { return x.trim(); }).filter(String);
}

function randomKey_(n) {
  var chars = 'abcdefghijkmnopqrstuvwxyzABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  var out = '';
  var bytes = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  for (var i = 0; i < n; i++) out += chars[parseInt(bytes.substr(i * 2 % 60, 2), 16) % chars.length];
  return out;
}

// FB IDs Vault - Google Sheet backend (Apps Script) + web page.
// SECURITY: PIN is stored as a salted hash, wrong tries lock the app (5 / 15 / 60 min), every change is written to the Audit tab.
// BACKUP: run setupDailyBackup() once from the editor to get a daily copy of the sheet in Drive (last 14 kept).
// Paste this whole file into Extensions > Apps Script, then Deploy > Web app (Execute as: Me, Who has access: Anyone).
// Note: the internal id 'UIDVault' in ping() is kept on purpose so older apps and sheets still recognise each other.
// ====== SETTINGS ======
const DEFAULT_PIN = '006464'; // Default PIN. If you changed the PIN from the app earlier, run resetPin() once from the editor.
const LOW_STOCK = 50;         // warn when remaining IDs fall below this
const VERSION = 22;           // the app checks this number to warn when the sheet script is old
const MAX_QTY = 1500;         // max IDs per order (a Sheets cell holds 50,000 characters)
// Telegram (optional): best to set TG_TOKEN and TG_CHAT in Project Settings > Script properties.
const TG_TOKEN = '';
const TG_CHAT  = '';

// CATEGORIES: the "Batch" column of Stock/Sold/Used holds a 2-letter code.
// 1st letter = name type (E English, M Muslim, H Hindu, X Mix). 2nd = gender (M Male, F Female, X Mix). Blank = XX.
const CAT_RE = /^[EMHX][MFX]$/;
const catOf_ = r => { const c = String(r[1] || '').trim(); return CAT_RE.test(c) ? c : 'XX'; };
const catMatch_ = (r, ty, ge) => { const c = catOf_(r); return (!ty || c[0] === ty) && (!ge || c[1] === ge); };
// FLAGS (Stock column E / Used column E / Sold column G): D = has DP, P = page created, A = has 2FA key, K = has cookies.
// The 2FA key and cookies themselves live in the Extra tab (UID | Auth | Cookie) so the Stock/Sold/Used tabs stay light.
const FLAG_KEYS = { dp: 'D', pg: 'P', fa: 'A', fk: 'K' };
const sel_ = q => ({ ty: q.ty || '', ge: q.ge || '', dp: q.dp || '', pg: q.pg || '', fa: q.fa || '', fk: q.fk || '' });
const selActive_ = s => !!(s.ty || s.ge || s.dp || s.pg || s.fa || s.fk);
const poolMatch_ = (r, s) => {
  if (!catMatch_(r, s.ty, s.ge)) return false;
  const f = String(r[4] || '');
  for (const k in FLAG_KEYS) {
    const v = s[k], has = f.indexOf(FLAG_KEYS[k]) >= 0;
    if ((v === 'y' && !has) || (v === 'n' && has)) return false;
  }
  return true;
};
const mergeFlags_ = (a, b) => { let o = ''; 'DPAK'.split('').forEach(c => { if (String(a || '').indexOf(c) >= 0 || String(b || '').indexOf(c) >= 0) o += c; }); return o; };

// PASSWORD: Stock sheet column D = Pass, Sold sheet column F = Pass (each ID keeps its own password).
// USED IDs: separate stock (Used) and separate orders (UsedSales). They never touch Stock / Sold / Sales.
// Used has the same columns as Stock (UID, Batch, Added, Pass, Flags). UsedSales keeps "Meta" = category.flags of every ID of the order (so Undo restores them).
const SH = {
  stock: ['Stock', ['UID', 'Batch', 'Added', 'Pass', 'Flags']],
  sold:  ['Sold',  ['UID', 'Customer', 'Date', 'Order', 'Batch', 'Pass', 'Flags']],
  sales: ['Sales', ['Order', 'Date', 'Customer', 'Qty', 'Rate', 'Amount', 'UIDs', 'Mode', 'Status', 'OpId', 'By']],
  bad:   ['Bad',   ['UID', 'Customer', 'Order', 'Date']],
  returns: ['Returns', ['UID', 'Customer', 'Order', 'Date']],
  ops:   ['Ops',   ['OpId', 'Order']],
  extra: ['Extra', ['UID', 'Auth', 'Cookie']],
  used:   ['Used',      ['UID', 'Batch', 'Added', 'Pass', 'Flags']],
  usales: ['UsedSales', ['Order', 'Date', 'Customer', 'Qty', 'Rate', 'Amount', 'UIDs', 'Status', 'Meta', 'By']],
  audit:  ['Audit', ['Time', 'Action', 'Detail']],
  ledger: ['Ledger', ['Date', 'Customer', 'Amount', 'Kind', 'Note']],
  sup:    ['Supplier', ['UID', 'Supplier']],
  phones: ['Phones', ['Customer', 'Phone']]
};

function doGet() {
  return HtmlService.createHtmlOutput(HTML).setTitle('FB IDs Vault')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {   // used by the offline-capable app (APK)
  let q = null;
  try { q = JSON.parse(e.postData.contents); } catch (x) {}
  return ContentService.createTextOutput(JSON.stringify(api(q))).setMimeType(ContentService.MimeType.JSON);
}

// ---------- sheet helpers ----------
const SHC_ = {};   // sheet objects and header checks are cached for one request (each lookup is slow in Apps Script)
function sh_(k) {
  if (SHC_[k]) return SHC_[k];
  const ss = SpreadsheetApp.getActiveSpreadsheet(), [name, head] = SH[k];
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(head);
    sh.getRange(1, 1, 1, head.length).setFontWeight('bold');
    sh.setFrozenRows(1);
  } else {   // upgrade older sheets: add any missing header (Pass / OpId / Flags ...)
    if (sh.getMaxColumns() < head.length) sh.insertColumnsAfter(sh.getMaxColumns(), head.length - sh.getMaxColumns());
    const cur = sh.getRange(1, 1, 1, head.length).getValues()[0];
    head.forEach((h, i) => { if (cur[i] === '') sh.getRange(1, i + 1).setValue(h).setFontWeight('bold'); });
  }
  SHC_[k] = sh;
  return sh;
}
function rows_(k) {
  const sh = sh_(k), n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, SH[k][1].length).getValues() : [];
}
function put_(k, rows, start) {
  if (!rows.length) return;
  const sh = sh_(k), end = start + rows.length - 1;
  if (end > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), end - sh.getMaxRows());
  sh.getRange(start, (k === 'sales' || k === 'usales') ? 7 : 1, rows.length, 1).setNumberFormat('@'); // UID = text
  if (k === 'stock') sh.getRange(start, 4, rows.length, 2).setNumberFormat('@');  // password + flags = text
  if (k === 'sold')  sh.getRange(start, 6, rows.length, 2).setNumberFormat('@');
  if (k === 'used')  sh.getRange(start, 4, rows.length, 2).setNumberFormat('@');  // password + flags = text
  if (k === 'usales') sh.getRange(start, 9, rows.length, 1).setNumberFormat('@'); // meta = text
  if (k === 'extra') sh.getRange(start, 1, rows.length, 3).setNumberFormat('@');
  if (k === 'phones') sh.getRange(start, 1, rows.length, 2).setNumberFormat('@');   // phone numbers = text
  sh.getRange(start, 1, rows.length, SH[k][1].length).setValues(rows);
}
const push_ = (k, rows) => put_(k, rows, sh_(k).getLastRow() + 1);
function rewrite_(k, rows) {
  const sh = sh_(k), n = sh.getLastRow() - 1;
  if (n > 0) sh.getRange(2, 1, n, SH[k][1].length).clearContent();
  put_(k, rows, 2);
}
// ---------- Extra tab: 2FA key + cookies per UID ----------
function extraMap_(uids) {
  const want = new Set((uids || []).map(u => String(u).trim()).filter(Boolean)), out = {};
  if (!want.size) return out;
  const sh = sh_('extra'), n = sh.getLastRow() - 1;
  if (n < 1) return out;
  const ids = sh.getRange(2, 1, n, 1).getValues();
  let lo = -1, hi = -1;
  ids.forEach((r, i) => { if (want.has(String(r[0]).trim())) { if (lo < 0) lo = i; hi = i; } });
  if (lo < 0) return out;
  const vals = sh.getRange(2 + lo, 2, hi - lo + 1, 2).getValues();
  for (let i = lo; i <= hi; i++) {
    const u = String(ids[i][0]).trim();
    if (want.has(u)) out[u] = [String(vals[i - lo][0] || ''), String(vals[i - lo][1] || '')];
  }
  return out;
}
const xOf_ = rows => extraMap_(rows.filter(r => /[AK]/.test(String(r[4] || ''))).map(r => String(r[0]).trim()));
function setExtra_(items) {   // items: [[uid, auth, cookie]]
  if (!items.length) return;
  const sh = sh_('extra'), n = sh.getLastRow() - 1, pos = new Map(), add = [];
  if (n > 0) sh.getRange(2, 1, n, 1).getValues().forEach((r, i) => pos.set(String(r[0]).trim(), i + 2));
  items.forEach(([u, a, c]) => {
    if (pos.has(u)) { const rr = pos.get(u); if (rr > 0) { if (a) sh.getRange(rr, 2).setValue(a); if (c) sh.getRange(rr, 3).setValue(c); } }
    else { add.push([u, a || '', c || '']); pos.set(u, -1); }
  });
  if (add.length) push_('extra', add);
}

// Live stock = Stock tab minus blank rows, duplicates and IDs already sold.
// Top of the list = oldest, bottom = freshest (last added).
function stock_(soldRows) {
  const sold = new Set((soldRows || rows_('sold')).map(r => String(r[0]).trim())), seen = new Set();
  return rows_('stock').filter(r => {
    const u = String(r[0]).trim();
    if (!u || sold.has(u) || seen.has(u)) return false;
    seen.add(u); return true;
  });
}
function prop_(k, fallback) {
  const v = PropertiesService.getScriptProperties().getProperty(k);
  return v ? v : fallback;
}
function notify_(msg) {
  const tok = prop_('TG_TOKEN', TG_TOKEN), chat = prop_('TG_CHAT', TG_CHAT);
  if (!tok || !chat) return;
  try { UrlFetchApp.fetch('https://api.telegram.org/bot' + tok + '/sendMessage',
    { method: 'post', payload: { chat_id: chat, text: msg }, muteHttpExceptions: true }); } catch (e) {}
}
function lowCheck_(before, after) {   // alert once, when stock crosses below the limit
  if (before >= LOW_STOCK && after < LOW_STOCK) notify_('Low stock: only ' + after + ' IDs left.');
}
function locked_(fn, quiet) {
  const l = LockService.getScriptLock(); l.waitLock(20000);
  try { const r = fn(); if (!quiet) bump_(); return r; } finally { l.releaseLock(); }
}
// Change signature: lets the app ask "has anything changed?" without the script reading every sheet.
// Any write through the app bumps REV; rows added/removed by hand in the sheet change the last-row numbers.
function bump_() { PropertiesService.getScriptProperties().setProperty('REV', String(Date.now())); }
function sig_() {
  return [sh_('stock').getLastRow(), sh_('sold').getLastRow(), sh_('sales').getLastRow(), sh_('bad').getLastRow(), sh_('extra').getLastRow(), sh_('used').getLastRow(),
    PropertiesService.getScriptProperties().getProperty('REV') || '0'].join('|');
}
// Run once from the Apps Script editor (pick this function, then Run): sets the PIN back to the default and clears the 5 minute lock.
function resetPin() {
  const P = PropertiesService.getScriptProperties(); P.deleteProperty('PINH'); P.setProperty('PIN', DEFAULT_PIN);
  const c = CacheService.getScriptCache(); c.remove('lock'); c.remove('fails'); c.remove('lockN');
}
function nextOrder_() {   // highest order number + 1 (safe even if rows were deleted)
  let m = 0;
  rows_('sales').forEach(r => { const n = Number(r[0]); if (n > m) m = n; });
  return m + 1;
}

// ---------- SECURITY ----------
// Cell text that starts with = + - @ would run as a formula in Sheets, so it is stored as plain text.
const safe_ = s => { s = String(s == null ? '' : s).replace(/[\u0000-\u001f\u007f]/g, ' ').trim(); return /^[=+\-@]/.test(s) ? "'" + s : s; };
function hash_(pin, salt) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + pin).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
function safeEq_(a, b) {   // constant-time compare
  a = String(a); b = String(b); let d = a.length ^ b.length;
  for (let i = 0; i < Math.max(a.length, b.length); i++) d |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return d === 0;
}
function hasPin_() {
  const P = PropertiesService.getScriptProperties();
  if (P.getProperty('PINH')) return true;
  const o = P.getProperty('PIN'); return o === null ? !!DEFAULT_PIN : !!o;
}
function isDefaultPin_() {
  const P = PropertiesService.getScriptProperties();
  if (P.getProperty('PINH') || !DEFAULT_PIN) return false;
  const o = P.getProperty('PIN'); return (o === null ? DEFAULT_PIN : o) === DEFAULT_PIN;
}
function setPin_(p) {
  const P = PropertiesService.getScriptProperties(), salt = Utilities.getUuid();
  P.setProperty('PINH', salt + '$' + hash_(p, salt)); P.deleteProperty('PIN');
}
function checkPin_(p) {
  p = String(p == null ? '' : p);
  const P = PropertiesService.getScriptProperties(), h = P.getProperty('PINH');
  if (h) { const i = h.indexOf('$'); return safeEq_(hash_(p, h.slice(0, i)), h.slice(i + 1)); }
  const o = P.getProperty('PIN'), cur = o === null ? DEFAULT_PIN : o, ok = safeEq_(p, cur);
  if (ok && cur && p !== DEFAULT_PIN) setPin_(p);   // upgrade an old plain-text PIN to a salted hash
  return ok;
}
const weakPin_ = p => /^(\d)\1+$/.test(p) || '01234567890'.indexOf(p) >= 0 || '09876543210'.indexOf(p) >= 0 || p === DEFAULT_PIN;
const AUDITED = { sell: 1, add: 1, setpass: 1, returns: 1, replacemany: 1, undo: 1, replace: 1, usedadd: 1, usedsell: 1, usedundo: 1, recat: 1, setcatlow: 1, setautocheck: 1, usedreturn: 1, usedreplace: 1, changepin: 1, toused: 1, ledgeradd: 1, setcost: 1, setstaffpin: 1, markbad: 1 };
function auditInfo_(q, r) {
  switch (q.action) {
    case 'sell': return 'Order #' + r.order + ', ' + q.customer + ', ' + (r.uids || []).length + ' IDs, ' + r.amount;
    case 'usedsell': return 'Used order #' + r.order + ', ' + q.customer + ', ' + (r.lines || []).length + ' IDs, ' + r.amount;
    case 'add': return r.added + ' added, ' + r.moved + ' updated';
    case 'usedadd': return r.added + ' used IDs added';
    case 'undo': return 'Order #' + q.order + ' undone';
    case 'usedundo': return 'Used order #' + q.order + ' undone';
    case 'returns': return (r.done || []).length + ' IDs returned';
    case 'replacemany': return (r.done || []).length + ' IDs replaced';
    case 'replace': return 'ID replaced, order #' + r.order;
    case 'setpass': return r.saved + ' passwords saved';
    case 'toused': return (r.done || []).length + ' IDs moved to Used stock';
    case 'ledgeradd': return (q.kind === 'paid' ? 'Payment ' : 'Udhaar ') + q.amount + ', ' + q.customer;
    case 'setcost': return 'Cost per ID changed';
    case 'markbad': return r.removed + ' + ' + r.removedUsed + ' dead IDs moved to Bad';
    case 'setstaffpin': return r.removed ? 'Staff PIN removed' : 'Staff PIN set';
    case 'recat': return r.changed + ' IDs edited (' + (q.used ? 'used' : 'main') + ')';
    case 'setcatlow': return 'Category low-stock limits changed';
    case 'setautocheck': return 'Auto-move dead IDs ' + (q.autobad ? 'on' : 'off');
    case 'usedreturn': return (r.done || []).length + ' used IDs returned';
    case 'usedreplace': return (r.done || []).length + ' used IDs replaced';
    case 'changepin': return 'PIN changed';
  }
  return '';
}
function audit_(action, detail) {
  try {
    const sh = sh_('audit');
    sh.appendRow([new Date(), String(action), safe_(detail).slice(0, 300)]);
    if (sh.getLastRow() > 3000) sh.deleteRows(2, 1000);   // keep the log small
  } catch (e) {}
}
function auditList_() {
  const tz = Session.getScriptTimeZone(), sh = sh_('audit'), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const take = Math.min(n, 100);
  return sh.getRange(n + 2 - take, 1, take, 3).getValues().reverse()
    .map(r => ({ time: Utilities.formatDate(new Date(r[0]), tz, 'dd MMM yyyy, hh:mm a'), action: r[1], detail: r[2] }));
}
// ---------- BACKUP (Drive) ----------
function backupNow() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), tz = Session.getScriptTimeZone();
  const it = DriveApp.getFoldersByName('FB IDs Vault Backups'), folder = it.hasNext() ? it.next() : DriveApp.createFolder('FB IDs Vault Backups');
  DriveApp.getFileById(ss.getId()).makeCopy('Backup ' + Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH-mm'), folder);
  const files = [], fi = folder.getFiles(); while (fi.hasNext()) files.push(fi.next());
  files.sort((a, b) => b.getDateCreated() - a.getDateCreated()).slice(14).forEach(f => f.setTrashed(true));   // keep the last 14
}
function setupDailyBackup() {   // run once from the editor
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'backupNow').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('backupNow').timeBased().everyDays(1).atHour(3).create();
}

// ---------- DAILY REPORT (Telegram) ----------
function dailyReport() {
  const s = stats_(), u = usedStats_(), m = money_(), due = m.dues.reduce((a, d) => a + (d.bal > 0 ? d.bal : 0), 0);
  notify_('FB IDs Vault daily report\nSold today: ' + s.today + ' IDs, earned ' + s.earnToday + '\nThis month: ' + s.month + ' IDs, earned ' + s.earnMonth
    + '\nStock left: ' + s.available + '\nUsed stock: ' + u.available + ' (sold ' + u.sold + ', earned ' + u.earn + ')'
    + '\nProfit today: ' + m.per.today.profit + ', month: ' + m.per.month.profit + '\nUdhaar pending: ' + due);
}
function setupDailyReport() {   // run once from the editor (needs TG_TOKEN and TG_CHAT)
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'dailyReport').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('dailyReport').timeBased().everyDays(1).atHour(21).create();
}

// ---------- STAFF PIN, MONEY, SUPPLIERS, UID CHECKER ----------
let ROLE_ = 'owner';   // 'owner' or 'staff' (set from the PIN that was sent)
const STAFF_OK = { login: 1, stats: 1, sell: 1, sync: 1, find: 1, bulkfind: 1, checkuids: 1, usedsell: 1, usedstats: 1, usedorders: 1, about: 1, getx: 1, phones: 1, setphone: 1 };
function roleOf_(p) {
  if (checkPin_(p)) { ROLE_ = 'owner'; return true; }
  const h = PropertiesService.getScriptProperties().getProperty('SPINH');
  if (h) { const i = h.indexOf('$'); if (safeEq_(hash_(String(p == null ? '' : p), h.slice(0, i)), h.slice(i + 1))) { ROLE_ = 'staff'; return true; } }
  return false;
}
function setStaffPin_(q) {
  const P = PropertiesService.getScriptProperties(), np = String(q.newPin || '');
  if (!np) { P.deleteProperty('SPINH'); return { ok: true, removed: true }; }
  if (!/^\d{4,10}$/.test(np)) return { ok: false, error: 'Staff PIN must be 4 to 10 digits' };
  if (weakPin_(np)) return { ok: false, error: 'PIN is too easy. Avoid repeated digits, 1234-style runs and the default PIN.' };
  if (checkPin_(np)) return { ok: false, error: 'Staff PIN must be different from the owner PIN' };
  const salt = Utilities.getUuid(); P.setProperty('SPINH', salt + '$' + hash_(np, salt));
  return { ok: true };
}
function ledgerAdd_(q) {   // udhaar (customer owes you) or payment received
  const cu = safe_(q.customer).slice(0, 60), amt = Number(q.amount), kind = q.kind === 'paid' ? 'paid' : 'due';
  if (!cu) return { ok: false, error: 'Enter customer name' };
  if (!Number.isFinite(amt) || amt <= 0 || amt > 1000000000) return { ok: false, error: 'Enter a valid amount' };
  sh_('ledger').appendRow([new Date(), cu, amt, kind, safe_(q.note).slice(0, 100)]);
  return { ok: true };
}
function setCost_(q) {
  const c = Number(q.cost), u = Number(q.ucost);
  if (!(c >= 0) || !(u >= 0)) return { ok: false, error: 'Enter valid costs' };
  const P = PropertiesService.getScriptProperties(); P.setProperty('COST', String(c)); P.setProperty('UCOST', String(u));
  return { ok: true };
}
function money_() {   // profit report + udhaar balances + supplier quality, in one call
  const P = PropertiesService.getScriptProperties(), cost = Number(P.getProperty('COST')) || 0, ucost = Number(P.getProperty('UCOST')) || 0, tz = Session.getScriptTimeZone();
  const t0 = new Date(); t0.setHours(0, 0, 0, 0); const m0 = new Date(t0.getFullYear(), t0.getMonth(), 1);
  const per = { today: { n: 0, earn: 0, cost: 0 }, month: { n: 0, earn: 0, cost: 0 }, all: { n: 0, earn: 0, cost: 0 } };
  const add = (rows, si, uc) => rows.forEach(r => {
    if (r[si] === 'Undone') return;
    const d = new Date(r[1]), n = Number(r[3]) || 0, e = Number(r[5]) || 0, ks = ['all']; if (d >= m0) ks.push('month'); if (d >= t0) ks.push('today');
    ks.forEach(k => { per[k].n += n; per[k].earn += e; per[k].cost += n * uc; });
  });
  add(rows_('sales'), 8, cost); add(rows_('usales'), 7, ucost);
  Object.keys(per).forEach(k => per[k].profit = per[k].earn - per[k].cost);
  const bal = {}, led = rows_('ledger');
  led.forEach(r => { const nm = String(r[1]).trim(), k = nm.toLowerCase(); if (!k) return; const b = bal[k] = bal[k] || { name: nm, bal: 0 }; b.bal += (r[3] === 'paid' ? -1 : 1) * (Number(r[2]) || 0); });
  const recent = led.slice(-15).reverse().map(r => ({ date: Utilities.formatDate(new Date(r[0]), tz, 'dd MMM, hh:mm a'), customer: r[1], amount: r[2], kind: r[3], note: r[4] }));
  const bad = new Set(rows_('bad').map(r => String(r[0]).trim())), sp = {};
  rows_('sup').forEach(r => { const nm = String(r[1]).trim() || 'Unknown', s = sp[nm] = sp[nm] || { name: nm, total: 0, bad: 0 }; s.total++; if (bad.has(String(r[0]).trim())) s.bad++; });
  return { ok: true, cost: cost, ucost: ucost, per: per, recent: recent,
    dues: Object.keys(bal).map(k => bal[k]).filter(x => Math.abs(x.bal) > 0.0001).sort((a, b) => b.bal - a.bal),
    suppliers: Object.keys(sp).map(k => sp[k]).sort((a, b) => b.total - a.total) };
}
// UID checker, two results only: live or dead.
// 1) Public Graph picture: a real photo = live. Not found = dead. No photo is ambiguous (a live account without DP looks the same as a disabled one),
// 2) so for "no photo" the public profile page is opened too: unavailable/404 = dead, a real name in the page title = live.
// If the page gives no clear answer the ID stays live (no-DP accounts are real) and is tagged "not verified". Rate-limit answers come back as unknown.
function pageState_(r) {
  const code = r.getResponseCode();
  if (code === 404) return 'gone';
  if (code !== 200) return 'unver';
  const t = r.getContentText().slice(0, 200000), title = ((t.match(/<title[^>]*>([^<]*)<\/title>/i) || [])[1] || '').trim().toLowerCase();
  if (/not found|isn.t available|unavailable/.test(title)) return 'gone';
  if (title && ['facebook', 'log in to facebook', 'log into facebook', 'facebook - log in or sign up', 'facebook \u2013 log in or sign up'].indexOf(title) < 0) return 'open';
  return 'unver';
}
function checkUids_(arr) {
  const list = parseUids_(arr).slice(0, 50), out = list.map(u => ({ u: u, s: 'unknown', w: '' })), amb = [];
  let pics;
  try { pics = UrlFetchApp.fetchAll(list.map(u => ({ url: 'https://graph.facebook.com/' + encodeURIComponent(u) + '/picture?redirect=false&type=normal', muteHttpExceptions: true, followRedirects: false }))); }
  catch (e) { const em = String(e.message || e); return { ok: false, error: /too many times|quota|limit/i.test(em) ? 'The Google daily limit for web requests is used up. Try again in a few hours.' : 'Check failed: ' + em }; }
  pics.forEach((r, i) => {
    try {
      const j = JSON.parse(r.getContentText());
      if (j && j.data) { if (j.data.is_silhouette) amb.push(i); else { out[i].s = 'live'; out[i].w = 'photo'; } }
      else if (j && j.error) {
        const ec = j.error.code, em = String(j.error.message || '');
        if ([4, 17, 32, 613].indexOf(ec) >= 0 || r.getResponseCode() === 429) return;   // rate limited: no verdict
        if (ec === 100 || ec === 803 || /does not exist/i.test(em)) { out[i].s = 'dead'; out[i].w = 'notfound'; }
        else out[i].w = 'blocked';   // token / permission / other Facebook error: NOT a verdict, never marked dead
      }
    } catch (e) {}
  });
  if (amb.length) {
    let pages = [];
    try { pages = UrlFetchApp.fetchAll(amb.map(i => ({ url: 'https://www.facebook.com/profile.php?id=' + encodeURIComponent(list[i]), muteHttpExceptions: true, followRedirects: false,
      headers: { 'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36', 'Accept-Language': 'en-US,en;q=0.9' } }))); } catch (e) {}
    amb.forEach((i, k) => { const v = pages[k] ? pageState_(pages[k]) : 'unver'; out[i].s = v === 'gone' ? 'dead' : 'live'; out[i].w = v; });
  }
  return { ok: true, list: out };
}

// Dead IDs found by the checker: move them from Stock / Used stock to the Bad tab. Sold IDs are never touched.
function markBad_(arr) {
  const list = parseUids_(arr);
  if (!list.length) return { ok: false, error: 'No UIDs found' };
  const set = new Set(list), now = new Date(), bad = new Set(rows_('bad').map(r => String(r[0]).trim()));
  const split = rows => { const keep = [], gone = []; rows.forEach(r => set.has(String(r[0]).trim()) ? gone.push(String(r[0]).trim()) : keep.push(r)); return { keep: keep, gone: gone }; };
  const a = split(stock_()), b = split(usedStock_());
  push_('bad', a.gone.concat(b.gone).filter(u => !bad.has(u)).map(u => [u, 'Checker', '', now]));   // Bad first, then remove: a crash never loses an ID
  if (a.gone.length) rewrite_('stock', a.keep);
  if (b.gone.length) rewrite_('used', b.keep);
  return { ok: true, removed: a.gone.length, removedUsed: b.gone.length, stats: stats_(), ustats: usedStats_() };
}

// ---------- API ----------
function api(q) {
  if (!q) return { ok: false, error: 'Bad request' };
  if (q.action === 'ping') return { ok: true, app: 'UIDVault', ver: VERSION };   // connection test from the app
  if (hasPin_()) {
    const c = CacheService.getScriptCache();
    if (c.get('lock')) return { ok: false, error: 'Too many wrong PINs. Try again later.' };
    if (!q.pin) return { ok: false, error: 'Enter your PIN' };
    if (!roleOf_(q.pin)) {
      const n = Number(c.get('fails') || 0) + 1;
      c.put('fails', String(n), 600);
      audit_('wrong_pin', 'attempt ' + n);
      if (n >= 5) {   // 1st lock 5 min, 2nd 15 min, then 60 min
        const k = Number(c.get('lockN') || 0) + 1, secs = [300, 900, 3600][Math.min(k - 1, 2)];
        c.put('lock', '1', secs); c.put('lockN', String(k), 21600); c.remove('fails');
        notify_('Security: 5 wrong PIN attempts. App locked for ' + (secs / 60) + ' min.');
      }
      return { ok: false, error: 'Wrong PIN' };
    }
    c.remove('fails'); c.remove('lockN');
  }
  if (ROLE_ !== 'owner' && !STAFF_OK[q.action]) return { ok: false, error: 'Not allowed with the staff PIN' };
  if (q.text && String(q.text).length > 2000000) return { ok: false, error: 'Pasted text is too large. Add it in smaller batches.' };
  try {
    const r = dispatch_(q);
    if (AUDITED[q.action] && r && r.ok) audit_(q.action, auditInfo_(q, r) + (ROLE_ === 'owner' ? '' : ' [staff]'));
    return r;
  } catch (e) { return { ok: false, error: String(e.message || e) }; }
}
function dispatch_(q) {
    switch (q.action) {
      case 'login': case 'stats': return { ok: true, stats: stats_() };
      case 'sell':      return locked_(() => sell_(q));
      case 'add':       return locked_(() => add_(q.text, q.cat, q.hasPw, q.flags, q.bad));
      case 'about':     return about_();
      case 'setpass':   return locked_(() => setPass_(q.uids, q.pass));
      case 'returns':   return locked_(() => returnMany_(q.uids));
      case 'replacemany': return locked_(() => replaceMany_(q.uids));
      case 'undo':      return locked_(() => undo_(q.order));
      case 'replace':   return locked_(() => replace_(q.uid));
      case 'usedstats':  return { ok: true, ustats: usedStats_() };
      case 'usedadd':    return locked_(() => usedAdd_(q.text, q.hasPw, q.pass));
      case 'usedsell':   return locked_(() => usedSell_(q));
      case 'usedorders': return { ok: true, orders: usedOrders_(q) };
      case 'usedundo':   return locked_(() => usedUndo_(q.order));
      case 'phones':    return phones_();
      case 'setphone':  return locked_(() => setPhone_(q), true);
      case 'recat':     return locked_(() => recat_(q));
      case 'catlow':    return { ok: true, limits: catLimits_() };
      case 'setcatlow': return locked_(() => setCatLow_(q));
      case 'autocheck': return autoInfo_();
      case 'setautocheck': return locked_(() => { PropertiesService.getScriptProperties().setProperty('AUTOBAD', q.autobad ? '1' : '0'); return { ok: true }; });
      case 'runcheck':  return autoCheckRun_(100, 40000);
      case 'setupnight': try { setupNightlyCheck(); return { ok: true }; } catch (e) { return { ok: false, error: 'Could not turn it on from here. Run setupNightlyCheck once from the Apps Script editor. (' + (e.message || e) + ')' }; }
      case 'staffreport': return staffReport_();
      case 'usedreturn': return locked_(() => usedReturnMany_(q.uids));
      case 'usedreplace': return locked_(() => usedReplaceMany_(q.uids));
      case 'usedlist':   return { ok: true, uids: usedStock_().map(r => String(r[0]).trim()) };
      case 'audit':     return { ok: true, list: auditList_() };
      case 'toused':    return locked_(() => toUsed_(q.uids));
      case 'bulkfind':  return bulkFind_(q.uids);
      case 'checkuids': return checkUids_(q.uids);
      case 'markbad':   return locked_(() => markBad_(q.uids));
      case 'money':     return money_();
      case 'ledgeradd': return locked_(() => ledgerAdd_(q));
      case 'setcost':   return locked_(() => setCost_(q));
      case 'setstaffpin': return locked_(() => setStaffPin_(q));
      case 'getx':      return { ok: true, x: extraMap_(parseUids_(q.uids)) };
      case 'find':      return find_(q.uid);
      case 'customers': return { ok: true, list: customers_(q) };
      case 'months':    return months_();
      case 'history':   return { ok: true, history: history_(q) };
      case 'changepin': return locked_(() => changePin_(q));
      case 'sync':      return locked_(() => sync_(q.ops, q.sig), true);
      default:          return { ok: false, error: 'Unknown action' };
    }
}

// Connection check: tells the app which spreadsheet this script is attached to and what it holds.
function about_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return { ok: true, ver: VERSION, name: ss.getName(), stock: stock_().length, sold: rows_('sold').length, orders: rows_('sales').length };
}

function changePin_(q) {
  const np = String(q.newPin || '');
  if (hasPin_() && !checkPin_(q.cur)) return { ok: false, error: 'Current PIN is wrong' };
  if (!/^\d{4,10}$/.test(np)) return { ok: false, error: 'New PIN must be 4 to 10 digits' };
  if (weakPin_(np)) return { ok: false, error: 'PIN is too easy. Avoid repeated digits, 1234-style runs and the default PIN.' };
  if (hasPin_() && checkPin_(np)) return { ok: false, error: 'New PIN must be different from the current PIN' };
  setPin_(np);
  notify_('Security: the PIN was changed.');
  return { ok: true };
}

function stats_() {
  const st = stock_(), so = rows_('sold'), sa = rows_('sales'), tz = Session.getScriptTimeZone();
  const t0 = new Date(); t0.setHours(0, 0, 0, 0);
  const m0 = new Date(t0.getFullYear(), t0.getMonth(), 1);
  const last7 = [];
  for (let i = 6; i >= 0; i--) {
    const d = new Date(t0); d.setDate(d.getDate() - i);
    last7.push({ k: d.getTime(), l: Utilities.formatDate(d, tz, 'EEE'), n: 0 });
  }
  let today = 0, month = 0, eT = 0, eM = 0, eA = 0;
  so.forEach(r => {
    const d = new Date(r[2]);
    if (d >= m0) { month++; if (d >= t0) today++; }
    const day = new Date(d); day.setHours(0, 0, 0, 0);
    const x = last7.find(y => y.k === day.getTime()); if (x) x.n++;
  });
  sa.forEach(r => {
    if (r[8] === 'Undone') return;
    const d = new Date(r[1]), a = Number(r[5]) || 0;
    eA += a; if (d >= m0) { eM += a; if (d >= t0) eT += a; }
  });
  return { available: st.length, sold: so.length, total: st.length + so.length, today, month,
    earnToday: ROLE_ === 'owner' ? eT : 0, earnMonth: ROLE_ === 'owner' ? eM : 0, earnAll: ROLE_ === 'owner' ? eA : 0, role: ROLE_, last7, low: st.length < LOW_STOCK, lowAt: LOW_STOCK, defPin: isDefaultPin_() };
}

// MIX mode: "mix" = some old IDs (taken from the top) + some fresh IDs (taken from the bottom), listed old first, fresh last.
// The order's Mode column then holds "Mix:<fresh count>", so Undo / Return / Replace know which IDs are the fresh ones.
function mixF_(qty, f) { return Math.max(0, Math.min(qty, Math.floor(Number(f) || 0))); }
function pickMix_(pool, qty, mode, freshN) {   // pool = oldest first
  if (mode === 'fresh') return pool.slice(pool.length - qty);
  if (mode === 'mix') { const f = mixF_(qty, freshN); return pool.slice(0, qty - f).concat(f ? pool.slice(pool.length - f) : []); }
  return pool.slice(0, qty);
}
function freshUid_(saleRow, uid) {   // is this ID in the fresh part of that order?
  const m = String(saleRow[7] || '');
  if (m === 'Fresh') return true;
  if (m.indexOf('Mix:') !== 0) return false;
  const F = Number(m.slice(4)) || 0, ls = String(saleRow[6]).split('\n').map(x => x.trim()), i = ls.indexOf(String(uid).trim());
  return i >= 0 && i >= ls.length - F;
}
const mixOk_ = (q, qty) => q.mode !== 'mix' || (Number.isInteger(Number(q.freshN)) && Number(q.freshN) >= 0 && Number(q.freshN) <= qty);
// Shared by sell_ and sellOp_. Write order matters: Sold first, Sales second, Stock last.
// stock_() already hides sold IDs, so a crash part-way never loses an ID.
function commitSale_(picked, rest, customer, when, rate, fresh, opId) {
  const uids = picked.map(r => String(r[0]).trim()), joined = uids.join('\n');
  if (joined.length > 45000) throw new Error('Order too large. Split it into smaller orders.');
  const order = nextOrder_();
  push_('sold', picked.map(r => [String(r[0]).trim(), customer, when, order, String(r[1] || ''), String(r[3] || ''), String(r[4] || '')]));
  push_('sales', [[order, when, customer, uids.length, rate, rate * uids.length, joined, (typeof fresh === 'string' ? fresh : (fresh ? 'Fresh' : 'Normal')), 'Active', opId || '', ROLE_]]);
  rewrite_('stock', rest);
  return { order, uids };
}

function sell_(q) {
  const customer = safe_(q.customer).slice(0, 60), qty = Number(q.qty);
  const rate = (q.rate === '' || q.rate == null) ? 0 : Number(q.rate);
  const fresh = q.mode === 'fresh';
  if (!customer) return { ok: false, error: 'Enter customer name' };
  if (!Number.isInteger(qty) || qty < 1) return { ok: false, error: 'Enter a valid quantity' };
  if (qty > MAX_QTY) return { ok: false, error: 'Maximum ' + MAX_QTY + ' IDs per order' };
  if (!Number.isFinite(rate) || rate < 0 || rate > 1000000000) return { ok: false, error: 'Rate must be a valid non-negative amount' };
  if (!mixOk_(q, qty)) return { ok: false, error: 'Fresh count must be between 0 and the quantity' };
  const sl = sel_(q), st = stock_(), pool = st.filter(r => poolMatch_(r, sl));
  if (pool.length < qty) return { ok: false, error: 'Only ' + pool.length + ' IDs left' + (selActive_(sl) ? ' in this selection' : '') + ', ' + qty + ' requested' };
  // Normal = oldest first, Fresh = most recently added (bottom of the list)
  const picked = pickMix_(pool, qty, q.mode, q.freshN);
  const take = new Set(picked.map(r => String(r[0]).trim())), rest = st.filter(r => !take.has(String(r[0]).trim()));
  const r = commitSale_(picked, rest, customer, new Date(), rate, q.mode === 'mix' ? 'Mix:' + mixF_(qty, q.freshN) : fresh, '');
  SpreadsheetApp.flush();
  lowCheck_(st.length, rest.length);
  catLowCheck_(catCounts_(st), catCounts_(rest));
  const pw = {}; picked.forEach(x => { if (x[3]) pw[String(x[0]).trim()] = String(x[3]); });
  return { ok: true, uids: r.uids, pw: pw, x: xOf_(picked), order: r.order, amount: rate * qty, stats: stats_() };
}

// Each line (hasPw true): UID|password|2FA key|cookies  (everything after the UID is optional; a line with only spaces/commas still works: "UID password").
// With hasPw false only UIDs are read. Returns [[uid, pass, auth, cookie]] in the order pasted.
function parseEntries_(text, hasPw) {
  const m = new Map();
  String(text || '').split(/\r?\n/).forEach(l => {
    l = l.trim(); if (!l) return;
    if (hasPw) {
      let u, p = '', a = '', c = '';
      if (/[|\t]/.test(l)) { const x = l.split(/[|\t]/); u = x[0].trim(); p = (x[1] || '').trim(); a = (x[2] || '').trim(); c = x.slice(3).join('|').trim(); }
      else { const x = l.match(/^(\S+?)(?:[\s,;:]+(.+))?$/); if (!x) return; u = x[1]; p = (x[2] || '').trim(); }
      if (u && !m.has(u)) m.set(u, [u, p, a, c]);
    } else l.split(/[\s,;]+/).forEach(u => { u = u.trim(); if (u && !m.has(u)) m.set(u, [u, '', '', '']); });
  });
  return Array.from(m.values());
}
function add_(text, cat, hasPw, flags, allowBad) { return addEntries_(parseEntries_(text, hasPw), cat, flags, allowBad); }
// ONE order only: new IDs always go to the bottom of Stock, in the order they were pasted
// (first line = oldest = nearer the top, last line = freshest = at the very bottom). Normal sells from the top, Fresh from the bottom.
// IDs already in stock are never added twice (their category / password / flags / 2FA / cookies can be updated). Sold IDs are skipped (use Returns).
// IDs marked Bad are skipped unless allowBad is true. flags = batch-wide letters, D (has DP) and/or P (page created).
function addEntries_(list, cat, flags, allowBad, supplier) {
  const code = (CAT_RE.test(String(cat)) && cat !== 'XX') ? String(cat) : '', bf = String(flags || '').replace(/[^DP]/g, '');
  if (!list.length) return { ok: false, error: 'No UIDs found' };
  const raw = rows_('stock'), inStock = new Map(), soldSet = new Set(), badSet = new Set();
  raw.forEach((r, i) => { const u = String(r[0]).trim(); if (u && !inStock.has(u)) inStock.set(u, i); });
  rows_('sold').forEach(r => soldSet.add(String(r[0]).trim()));
  rows_('bad').forEach(r => badSet.add(String(r[0]).trim()));
  const fresh = [], ex = [], skip = { stock: 0, sold: 0, bad: 0 }; let moved = 0;
  list.forEach(([u, p, a, c]) => {
    const f = bf + (a ? 'A' : '') + (c ? 'K' : '');
    if (soldSet.has(u)) { skip.sold++; return; }
    if (inStock.has(u)) {                          // already in stock: only update category / password / flags / extra data
      const r = raw[inStock.get(u)]; let ch = false;
      if (code && String(r[1] || '').trim() !== code) { r[1] = code; ch = true; }
      if (p && String(r[3] || '') !== p) { r[3] = p; ch = true; }
      const nf = mergeFlags_(r[4], f); if (nf !== String(r[4] || '')) { r[4] = nf; ch = true; }
      if (a || c) { ex.push([u, a, c]); ch = true; }
      if (ch) moved++; else skip.stock++;
      return;
    }
    if (badSet.has(u) && !allowBad) { skip.bad++; return; }
    fresh.push([u, code, new Date(), p, mergeFlags_('', f)]);
    if (a || c) ex.push([u, a, c]);
  });
  setExtra_(ex);                                   // extra data first, so a flag never points at missing data
  if (moved) rewrite_('stock', raw);
  push_('stock', fresh);
  if (supplier && fresh.length) push_('sup', fresh.map(r => [r[0], safe_(supplier).slice(0, 40)]));                           // always at the bottom, in pasted order
  return { ok: true, added: fresh.length, moved: moved, duplicates: skip.stock + skip.sold + skip.bad, skip: skip, stats: stats_() };
}

function undo_(order) {
  const sales = rows_('sales'), i = sales.findIndex(r => String(r[0]) === String(order));
  if (i < 0 || sales[i][8] === 'Undone') return { ok: false, error: 'Order not found or already undone' };
  const back = [], keep = [];
  rows_('sold').forEach(r => String(r[3]) === String(order) ? back.push([String(r[0]), String(r[4] || ''), new Date(), String(r[5] || ''), String(r[6] || '')]) : keep.push(r));
  // Stock first, then Sold: a crash in between can only create a harmless duplicate, never a lost ID.
  // Fresh orders return to the end (still fresh), normal orders return to the top (still old).
  const cur = stock_();
  if (sales[i][7] === 'Fresh') rewrite_('stock', cur.concat(back));
  else if (String(sales[i][7]).indexOf('Mix:') === 0) rewrite_('stock', back.filter(r => !freshUid_(sales[i], r[0])).concat(cur, back.filter(r => freshUid_(sales[i], r[0]))));   // old part to the top, fresh part to the bottom
  else rewrite_('stock', back.concat(cur));
  rewrite_('sold', keep);
  sh_('sales').getRange(i + 2, 9).setValue('Undone');
  return { ok: true, stats: stats_() };
}

function replace_(uid) {
  uid = String(uid || '').trim();
  const so = rows_('sold'), i = so.findIndex(r => String(r[0]) === uid);
  if (i < 0) return { ok: false, error: 'That UID is not in Sold' };
  const st = stock_();
  if (!st.length) return { ok: false, error: 'No stock left' };
  const old = so[i], sales = rows_('sales'), k = sales.findIndex(r => String(r[0]) === String(old[3]));
  const fresh = k >= 0 && freshUid_(sales[k], uid);          // an ID from the fresh part gets a fresh replacement
  const code = String(old[4] || '').trim() || 'XX';          // same category first, else any
  const oldF = String(old[6] || ''), same = st.filter(r => catOf_(r) === code), sameF = same.filter(r => String(r[4] || '') === oldF), pool = sameF.length ? sameF : (same.length ? same : st);
  const pick = fresh ? pool[pool.length - 1] : pool[0], nu = String(pick[0]).trim();
  push_('bad', [[uid, old[1], old[3], new Date()]]);
  so[i] = [nu, old[1], old[2], old[3], String(pick[1] || ''), String(pick[3] || ''), String(pick[4] || '')];
  rewrite_('sold', so);
  if (k >= 0) sh_('sales').getRange(k + 2, 7).setValue(String(sales[k][6]).split('\n').map(x => x === uid ? nu : x).join('\n'));
  rewrite_('stock', st.filter(r => r !== pick));
  return { ok: true, newUid: nu, newPass: String(pick[3] || ''), x: xOf_([pick]), customer: old[1], order: old[3], stats: stats_() };
}

// ---------- USED IDs (separate stock + separate sales) ----------
// Used IDs have their own tabs: Used (stock) and UsedSales (orders). Main Stock / Sold / Sales / Returns are never touched.
// Used works exactly like the main stock: category, DP / Page flags, password, 2FA key, cookies, supplier, Normal / Fresh selling.
function usedStock_() {
  const seen = new Set();
  return rows_('used').filter(r => { const u = String(r[0]).trim(); if (!u || seen.has(u)) return false; seen.add(u); return true; });
}
function usedStats_() {   // same numbers as the main dashboard: today / month / total, last 7 days, categories
  const tz = Session.getScriptTimeZone(), t0 = new Date(); t0.setHours(0, 0, 0, 0);
  const m0 = new Date(t0.getFullYear(), t0.getMonth(), 1), last7 = [];
  for (let i = 6; i >= 0; i--) { const d = new Date(t0); d.setDate(d.getDate() - i); last7.push({ k: d.getTime(), l: Utilities.formatDate(d, tz, 'EEE'), n: 0 }); }
  let sold = 0, earn = 0, orders = 0, today = 0, month = 0, eT = 0, eM = 0;
  rows_('usales').forEach(r => {
    if (r[7] === 'Undone') return;
    const n = Number(r[3]) || 0, a = Number(r[5]) || 0, d = new Date(r[1]);
    orders++; sold += n; earn += a;
    if (d >= m0) { month += n; eM += a; if (d >= t0) { today += n; eT += a; } }
    const day = new Date(d); day.setHours(0, 0, 0, 0);
    const x = last7.find(y => y.k === day.getTime()); if (x) x.n += n;
  });
  const us = usedStock_(), groups = {};
  us.forEach(r => { const k = catOf_(r) + '.' + String(r[4] || ''); groups[k] = (groups[k] || 0) + 1; });   // category counts (also used by the Used sell filters)
  const own = ROLE_ === 'owner';
  return { available: us.length, sold: sold, earn: own ? earn : 0, orders: orders, today: today, month: month, earnToday: own ? eT : 0, earnMonth: own ? eM : 0, last7: last7, groups: groups };
}
// Old simple entry point (kept so older apps still work): hasPw = lines are UID|password.
function usedAdd_(text, hasPw, pass) {
  const p0 = String(pass || '').trim();
  return usedAddEntries_(parseEntries_(text, hasPw).map(([u, p, a, c]) => [u, p || p0, a, c]), '', '', false, '');
}
// Same rules as addEntries_, but into the Used tab. Always at the bottom, in pasted order.
// IDs already in Used are updated, not duplicated. IDs that are in the main Stock or main Sold are skipped (an ID can never be in two stocks).
function usedAddEntries_(list, cat, flags, allowBad, supplier) {
  const code = (CAT_RE.test(String(cat)) && cat !== 'XX') ? String(cat) : '', bf = String(flags || '').replace(/[^DP]/g, '');
  if (!list.length) return { ok: false, error: 'No UIDs found' };
  const raw = rows_('used'), inUsed = new Map(), badSet = new Set(), mainSet = new Set(), soldSet = new Set();
  raw.forEach((r, i) => { const u = String(r[0]).trim(); if (u && !inUsed.has(u)) inUsed.set(u, i); });
  rows_('bad').forEach(r => badSet.add(String(r[0]).trim()));
  rows_('sold').forEach(r => soldSet.add(String(r[0]).trim()));
  rows_('stock').forEach(r => mainSet.add(String(r[0]).trim()));
  const fresh = [], ex = [], skip = { stock: 0, sold: 0, bad: 0 }; let moved = 0;
  list.forEach(([u, p, a, c]) => {
    const f = bf + (a ? 'A' : '') + (c ? 'K' : '');
    if (soldSet.has(u)) { skip.sold++; return; }
    if (inUsed.has(u)) {
      const r = raw[inUsed.get(u)]; let ch = false;
      if (code && String(r[1] || '').trim() !== code) { r[1] = code; ch = true; }
      if (p && String(r[3] || '') !== p) { r[3] = p; ch = true; }
      const nf = mergeFlags_(r[4], f); if (nf !== String(r[4] || '')) { r[4] = nf; ch = true; }
      if (a || c) { ex.push([u, a, c]); ch = true; }
      if (ch) moved++; else skip.stock++;
      return;
    }
    if (mainSet.has(u)) { skip.stock++; return; }
    if (badSet.has(u) && !allowBad) { skip.bad++; return; }
    fresh.push([u, code, new Date(), p, mergeFlags_('', f)]);
    if (a || c) ex.push([u, a, c]);
  });
  setExtra_(ex);                                   // extra data first, so a flag never points at missing data
  if (moved) rewrite_('used', raw);
  push_('used', fresh);
  if (supplier && fresh.length) push_('sup', fresh.map(r => [r[0], safe_(supplier).slice(0, 40)]));
  return { ok: true, added: fresh.length, moved: moved, duplicates: skip.stock + skip.sold + skip.bad, skip: skip, ustats: usedStats_() };
}
function usedSell_(q) {
  const customer = safe_(q.customer).slice(0, 60), qty = Number(q.qty);
  const rate = (q.rate === '' || q.rate == null) ? 0 : Number(q.rate);
  if (!customer) return { ok: false, error: 'Enter customer name' };
  if (!Number.isInteger(qty) || qty < 1) return { ok: false, error: 'Enter a valid quantity' };
  if (qty > MAX_QTY) return { ok: false, error: 'Maximum ' + MAX_QTY + ' IDs per order' };
  if (!Number.isFinite(rate) || rate < 0 || rate > 1000000000) return { ok: false, error: 'Rate must be a valid non-negative amount' };
  if (!mixOk_(q, qty)) return { ok: false, error: 'Fresh count must be between 0 and the quantity' };
  const sl = sel_(q), st = usedStock_(), pool = st.filter(r => poolMatch_(r, sl));
  if (pool.length < qty) return { ok: false, error: 'Only ' + pool.length + ' used IDs left' + (selActive_(sl) ? ' in this selection' : '') + ', ' + qty + ' requested' };
  const picked = pickMix_(pool, qty, q.mode, q.freshN);   // Normal = oldest first, Fresh = newest, Mix = old on top + fresh at the bottom
  const take = new Set(picked.map(r => String(r[0]).trim())), rest = st.filter(r => !take.has(String(r[0]).trim()));
  const uids = picked.map(r => String(r[0]).trim());
  const lines = picked.map(r => { const u = String(r[0]).trim(), p = String(r[3] || ''); return p ? u + '|' + p : u; });
  const joined = lines.join('\n');
  if (joined.length > 45000) return { ok: false, error: 'Order too large. Split it into smaller orders.' };
  const meta = picked.map(r => String(r[1] || '').trim() + '.' + String(r[4] || '')).join(',');   // category.flags of every ID, for Undo
  let m = 0; rows_('usales').forEach(r => { const n = Number(r[0]); if (n > m) m = n; });
  const order = m + 1;
  push_('usales', [[order, new Date(), customer, qty, rate, rate * qty, joined, 'Active', meta, ROLE_]]);   // order first, stock last: a crash never loses an ID
  rewrite_('used', rest);
  SpreadsheetApp.flush();
  const pw = {}, fl = {}; picked.forEach(r => { const u = String(r[0]).trim(); if (r[3]) pw[u] = String(r[3]); if (r[4]) fl[u] = String(r[4]); });
  return { ok: true, uids: uids, lines: lines, pw: pw, fl: fl, x: xOf_(picked), order: order, amount: rate * qty, ustats: usedStats_() };
}
const metaOf_ = s => String(s || '').split(',').map(x => { const i = x.indexOf('.'); return i < 0 ? ['', ''] : [x.slice(0, i), x.slice(i + 1)]; });
function usedOrders_(q) {
  const tz = Session.getScriptTimeZone(), rg = monthRange_(q && q.month);
  return rows_('usales').reverse().filter(r => { if (!rg) return true; const t = new Date(r[1]).getTime(); return t >= rg[0] && t < rg[1]; }).slice(0, 200).map(r => { const mt = metaOf_(r[8]); return { order: r[0], ts: new Date(r[1]).getTime(), date: Utilities.formatDate(new Date(r[1]), tz, 'dd MMM yyyy, hh:mm a'),
    customer: r[2], qty: r[3], rate: ROLE_ === 'owner' ? r[4] : 0, amount: ROLE_ === 'owner' ? r[5] : 0, lines: String(r[6]).split('\n'), fl: mt.map(x => x[1]), status: r[7] }; });
}
function usedUndo_(order) {
  const sales = rows_('usales'), i = sales.findIndex(r => String(r[0]) === String(order));
  if (i < 0 || sales[i][7] === 'Undone') return { ok: false, error: 'Order not found or already undone' };
  const mt = metaOf_(sales[i][8]);
  const back = parseEntries_(String(sales[i][6]), true).map(([u, p], k) => [u, (mt[k] || ['', ''])[0], new Date(), p, (mt[k] || ['', ''])[1]]);
  rewrite_('used', back.concat(usedStock_()));   // back to the top (still old), with category and flags
  sh_('usales').getRange(i + 2, 8).setValue('Undone');
  return { ok: true, ustats: usedStats_() };
}

// Customer gives used IDs back: they leave the used order (amount is reduced) and go to the TOP of the Used stock.
function usedReturnMany_(arr) {
  const list = parseUids_(arr);
  if (!list.length) return { ok: false, error: 'No UIDs found' };
  const sales = rows_('usales'), want = new Set(list), missing = new Set(list), back = [], done = [], edits = [], now = new Date();
  sales.forEach((r, i) => {
    if (r[7] === 'Undone') return;
    const ls = String(r[6]).split('\n'), mt = metaOf_(r[8]), kl = [], km = []; let ch = false;
    ls.forEach((ln, k) => {
      const q = ln.indexOf('|'), u = (q < 0 ? ln : ln.slice(0, q)).trim(), p = q < 0 ? '' : ln.slice(q + 1), m = mt[k] || ['', ''];
      if (u && want.has(u) && missing.has(u)) { missing.delete(u); back.push([u, m[0], now, p, m[1]]); done.push({ uid: u, customer: r[2], order: r[0] }); ch = true; }
      else { kl.push(ln); km.push(m[0] + '.' + m[1]); }
    });
    if (ch) edits.push([i, kl, km]);
  });
  if (!done.length) return { ok: true, done: done, missing: Array.from(missing), ustats: usedStats_() };
  rewrite_('used', back.concat(usedStock_()));   // stock first, then the order: a crash can only make a harmless duplicate
  const sh = sh_('usales');
  edits.forEach(([i, kl, km]) => { const rate = Number(sales[i][4]) || 0;
    sh.getRange(i + 2, 4).setValue(kl.length); sh.getRange(i + 2, 6).setValue(rate * kl.length);
    sh.getRange(i + 2, 7).setValue(kl.join('\n')); sh.getRange(i + 2, 9).setValue(km.join(','));
    if (!kl.length) sh.getRange(i + 2, 8).setValue('Undone'); });
  return { ok: true, done: done, missing: Array.from(missing), ustats: usedStats_() };
}
// Used IDs that do not log in: each goes to Bad and the customer gets a new ID from the Used stock (same category first).
function usedReplaceMany_(arr) {
  const list = parseUids_(arr);
  if (!list.length) return { ok: false, error: 'No UIDs found' };
  const sales = rows_('usales'), pool = usedStock_().slice(), missing = new Set(list), done = [], noStock = [], badRows = [], picks = [], edits = new Map(), now = new Date();
  sales.forEach((r, i) => {
    if (r[7] === 'Undone') return;
    const ls = String(r[6]).split('\n'), mt = metaOf_(r[8]); let ch = false;
    ls.forEach((ln, k) => {
      const q = ln.indexOf('|'), u = (q < 0 ? ln : ln.slice(0, q)).trim();
      if (!u || !missing.has(u)) return;
      missing.delete(u);
      if (!pool.length) { noStock.push(u); return; }
      const m = mt[k] || ['', ''], code = m[0] || 'XX', same = pool.filter(x => catOf_(x) === code), sameF = same.filter(x => String(x[4] || '') === m[1]);
      const from = sameF.length ? sameF : (same.length ? same : pool), pick = from[0], nu = String(pick[0]).trim(), np = String(pick[3] || '');
      pool.splice(pool.indexOf(pick), 1);
      ls[k] = np ? nu + '|' + np : nu; mt[k] = [String(pick[1] || '').trim(), String(pick[4] || '')];
      badRows.push([u, r[2], r[0], now]); picks.push(pick); done.push({ old: u, nu: nu, customer: r[2], order: r[0] }); ch = true;
    });
    if (ch) edits.set(i, [ls, mt]);
  });
  if (!done.length) return { ok: true, done: done, missing: Array.from(missing), noStock: noStock, ustats: usedStats_() };
  push_('bad', badRows);   // Bad first, then the order, then the stock
  const sh = sh_('usales');
  edits.forEach(([ls, mt], i) => { sh.getRange(i + 2, 7).setValue(ls.join('\n')); sh.getRange(i + 2, 9).setValue(mt.map(x => x[0] + '.' + x[1]).join(',')); });
  rewrite_('used', pool);
  const pw = {}, fl = {}; picks.forEach(x => { const u = String(x[0]).trim(); if (x[3]) pw[u] = String(x[3]); if (x[4]) fl[u] = String(x[4]); });
  return { ok: true, done: done, missing: Array.from(missing), noStock: noStock, pw: pw, fl: fl, x: xOf_(picks), ustats: usedStats_() };
}

// ---------- v19: category alerts, bulk edit, auto UID check, staff report ----------
const CAT_NAMES_ = { E: 'English', M: 'Muslim', H: 'Hindu', X: 'Mix' }, GEN_NAMES_ = { M: 'Male', F: 'Female', X: 'Mix' };
const catName_ = k => (CAT_NAMES_[k[0]] || 'Mix') + ' ' + (GEN_NAMES_[k[1]] || 'Mix');
function catCounts_(rows) { const c = {}; rows.forEach(r => { const k = catOf_(r); c[k] = (c[k] || 0) + 1; }); return c; }
function catLimits_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('CATLOW') || '{}'); } catch (e) { return {}; } }
function catLowCheck_(b, a) {   // alert once, when a category crosses below its own limit
  if (!b || !a) return;
  const L = catLimits_();
  Object.keys(L).forEach(k => { const lim = Number(L[k]) || 0; if (lim > 0 && (b[k] || 0) >= lim && (a[k] || 0) < lim) notify_('Low stock: ' + catName_(k) + ' only ' + (a[k] || 0) + ' IDs left (limit ' + lim + ').'); });
}
function setCatLow_(q) {
  const L = {}, src = q.limits || {};
  Object.keys(src).forEach(k => { if (!CAT_RE.test(k)) return; const n = Number(src[k]); if (Number.isFinite(n) && n > 0 && n < 1000000) L[k] = Math.floor(n); });
  PropertiesService.getScriptProperties().setProperty('CATLOW', JSON.stringify(L));
  return { ok: true, limits: L };
}
// Change category and / or DP / Page flag of IDs already in stock (main or used).
function recat_(q) {
  const list = parseUids_(q.uids), tab = q.used ? 'used' : 'stock';
  if (!list.length) return { ok: false, error: 'No UIDs found' };
  const ty = /^[EMHX]$/.test(String(q.ty)) ? String(q.ty) : '', ge = /^[MFX]$/.test(String(q.ge)) ? String(q.ge) : '';
  const fl = [['dp', 'D'], ['pg', 'P']].filter(x => q[x[0]] === 'y' || q[x[0]] === 'n');
  if (!ty && !ge && !fl.length) return { ok: false, error: 'Choose at least one change' };
  const want = new Set(list), hit = new Set(), raw = rows_(tab); let changed = 0;
  raw.forEach(r => {
    const u = String(r[0]).trim(); if (!want.has(u)) return; hit.add(u); let ch = false;
    if (ty || ge) { const c = catOf_(r), nc = (ty || c[0]) + (ge || c[1]); if (nc !== c) { r[1] = nc === 'XX' ? '' : nc; ch = true; } }
    const f0 = String(r[4] || ''); let f = f0;
    fl.forEach(([k, letter]) => { const has = f.indexOf(letter) >= 0; if (q[k] === 'y' && !has) f += letter; if (q[k] === 'n' && has) f = f.split(letter).join(''); });
    f = mergeFlags_(f, '');
    if (f !== f0) { r[4] = f; ch = true; }
    if (ch) changed++;
  });
  if (changed) rewrite_(tab, raw);
  return { ok: true, changed: changed, found: hit.size, missing: list.filter(u => !hit.has(u)), stats: stats_(), ustats: usedStats_() };
}
// AUTO UID CHECK: every run checks the next part of the stock (main + used), the position is remembered, so the whole stock is covered in rounds.
function autoCheckRun_(max, ms) {
  const P = PropertiesService.getScriptProperties(), tz = Session.getScriptTimeZone();
  const all = stock_().map(r => String(r[0]).trim()).concat(usedStock_().map(r => String(r[0]).trim()));
  if (!all.length) return { ok: true, checked: 0, dead: [], moved: 0, total: 0 };
  let pos = Number(P.getProperty('CKPOS')) || 0; if (pos >= all.length) pos = 0;
  const slice = all.slice(pos, pos + max), dead = [], t0 = Date.now(); let n = 0;
  for (let i = 0; i < slice.length; i += 50) {
    if (Date.now() - t0 > ms) break;
    const part = slice.slice(i, i + 50), r = checkUids_(part);
    if (!r.ok) break;
    r.list.forEach(x => { if (x.s === 'dead') dead.push(x.u); });
    n += part.length;
  }
  P.setProperty('CKPOS', String(pos + n >= all.length ? 0 : pos + n));
  let moved = 0;
  if (dead.length && P.getProperty('AUTOBAD') === '1') { const m = locked_(() => markBad_(dead)); moved = (m.removed || 0) + (m.removedUsed || 0); }
  const last = { when: Utilities.formatDate(new Date(), tz, 'dd MMM yyyy, hh:mm a'), checked: n, total: all.length, dead: dead.slice(0, 300), moved: moved };
  P.setProperty('CKLAST', JSON.stringify(last));
  audit_('auto_check', n + ' checked, ' + dead.length + ' dead, ' + moved + ' moved to Bad');
  if (dead.length) notify_('Auto UID check: ' + dead.length + ' dead IDs found out of ' + n + ' checked.' + (moved ? ' ' + moved + ' moved to Bad.' : ' Open the app, Settings, Auto UID check to see them.'));
  return { ok: true, checked: n, dead: dead, moved: moved, total: all.length };
}
function nightlyCheck() { autoCheckRun_(300, 240000); }
function setupNightlyCheck() {   // run once from the editor (or from the app)
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'nightlyCheck').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('nightlyCheck').timeBased().everyDays(1).atHour(2).create();
}
function autoInfo_() {
  const P = PropertiesService.getScriptProperties(); let trig = null, last = null;
  try { trig = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'nightlyCheck'); } catch (e) {}
  try { last = JSON.parse(P.getProperty('CKLAST') || 'null'); } catch (e) {}
  return { ok: true, autobad: P.getProperty('AUTOBAD') === '1', trigger: trig, last: last };
}
// What the Staff PIN sold (main + used) and its latest actions.
function staffReport_() {
  const t0 = new Date(); t0.setHours(0, 0, 0, 0); const m0 = new Date(t0.getFullYear(), t0.getMonth(), 1), tz = Session.getScriptTimeZone();
  const per = { today: { orders: 0, ids: 0, amount: 0 }, month: { orders: 0, ids: 0, amount: 0 }, all: { orders: 0, ids: 0, amount: 0 } };
  const add = (rows, si, bi) => rows.forEach(r => {
    if (r[si] === 'Undone' || String(r[bi]) !== 'staff') return;
    const d = new Date(r[1]), n = Number(r[3]) || 0, a = Number(r[5]) || 0, ks = ['all']; if (d >= m0) ks.push('month'); if (d >= t0) ks.push('today');
    ks.forEach(k => { per[k].orders++; per[k].ids += n; per[k].amount += a; });
  });
  add(rows_('sales'), 8, 10); add(rows_('usales'), 7, 9);
  const sh = sh_('audit'), n = sh.getLastRow() - 1; let recent = [];
  if (n > 0) { const take = Math.min(n, 400);
    recent = sh.getRange(n + 2 - take, 1, take, 3).getValues().reverse().filter(r => String(r[2]).indexOf('[staff]') >= 0).slice(0, 30)
      .map(r => ({ time: Utilities.formatDate(new Date(r[0]), tz, 'dd MMM, hh:mm a'), action: r[1], detail: String(r[2]).replace(' [staff]', '') })); }
  return { ok: true, per: per, recent: recent };
}

// WhatsApp numbers per customer (shared by every device) + pending udhaar per customer (owner only).
function phones_() {
  const ph = {}, dues = {};
  rows_('phones').forEach(r => { const k = String(r[0]).trim().toLowerCase(), p = String(r[1]).replace(/\D/g, ''); if (k && p) ph[k] = p; });
  if (ROLE_ === 'owner') {
    const b = {};
    rows_('ledger').forEach(r => { const k = String(r[1]).trim().toLowerCase(); if (!k) return; b[k] = (b[k] || 0) + (r[3] === 'paid' ? -1 : 1) * (Number(r[2]) || 0); });
    Object.keys(b).forEach(k => { if (b[k] > 0.0001) dues[k] = b[k]; });
  }
  return { ok: true, phones: ph, dues: dues };
}
function setPhone_(q) {
  const name = safe_(q.customer).slice(0, 60), p = String(q.phone || '').replace(/\D/g, '');
  if (!name) return { ok: false, error: 'Enter customer name' };
  if (p.length < 8 || p.length > 15) return { ok: false, error: 'Enter a valid WhatsApp number' };
  const k = name.toLowerCase(), rows = rows_('phones'), i = rows.findIndex(r => String(r[0]).trim().toLowerCase() === k);
  if (i >= 0) sh_('phones').getRange(i + 2, 2).setNumberFormat('@').setValue(p); else push_('phones', [[name, p]]);
  return { ok: true };
}

// Take IDs out of a sold order and put them in the Used stock instead of the main stock.
function toUsed_(arr) {
  const r = returnMany_(arr);                       // leaves the order, lands in Stock
  if (!r.ok || !(r.done || []).length) return r;
  const set = new Set(r.done.map(x => x.uid)), moved = [], keep = [];
  rows_('stock').forEach(x => set.has(String(x[0]).trim()) ? moved.push([String(x[0]).trim(), String(x[1] || ''), new Date(), String(x[3] || ''), String(x[4] || '')]) : keep.push(x));
  push_('used', moved);                             // Used first, Stock second: a crash never loses an ID
  rewrite_('stock', keep);
  r.moved = moved.length; r.ustats = usedStats_(); r.stats = stats_();
  return r;
}
// Month helpers: every month on its own (orders, customers, used orders and the Monthly report).
function monthRange_(s) {
  const m = /^(\d{4})-(\d{2})$/.exec(String(s || ''));
  return m ? [new Date(+m[1], +m[2] - 1, 1).getTime(), new Date(+m[1], +m[2], 1).getTime()] : null;
}
function months_() {
  const P = PropertiesService.getScriptProperties(), cost = Number(P.getProperty('COST')) || 0, ucost = Number(P.getProperty('UCOST')) || 0, tz = Session.getScriptTimeZone(), M = {};
  const get = d => { const dt = new Date(d); if (isNaN(dt.getTime())) return null; const k = Utilities.formatDate(dt, tz, 'yyyy-MM');
    return M[k] || (M[k] = { month: k, orders: 0, ids: 0, earn: 0, uorders: 0, uids: 0, uearn: 0, due: 0, paid: 0, cust: {} }); };
  rows_('sales').forEach(r => { if (r[8] === 'Undone') return; const m = get(r[1]); if (!m) return; m.orders++; m.ids += Number(r[3]) || 0; m.earn += Number(r[5]) || 0; m.cust[String(r[2]).trim().toLowerCase()] = 1; });
  rows_('usales').forEach(r => { if (r[7] === 'Undone') return; const m = get(r[1]); if (!m) return; m.uorders++; m.uids += Number(r[3]) || 0; m.uearn += Number(r[5]) || 0; m.cust[String(r[2]).trim().toLowerCase()] = 1; });
  rows_('ledger').forEach(r => { const m = get(r[0]); if (!m) return; if (r[3] === 'paid') m.paid += Number(r[2]) || 0; else m.due += Number(r[2]) || 0; });
  const list = Object.keys(M).sort().reverse().slice(0, 36).map(k => { const m = M[k], y = +k.slice(0, 4), mo = +k.slice(5);
    return { month: k, label: Utilities.formatDate(new Date(y, mo - 1, 1), tz, 'MMM yyyy'), orders: m.orders, customers: Object.keys(m.cust).length, ids: m.ids, earn: m.earn,
      uorders: m.uorders, uids: m.uids, uearn: m.uearn, profit: m.earn - m.ids * cost + m.uearn - m.uids * ucost, due: m.due, paid: m.paid }; });
  return { ok: true, list: list };
}
// Where is each UID? (stock / sold / used / bad / none)
function bulkFind_(arr) {
  const list = parseUids_(arr).slice(0, 3000), so = new Map(), bad = new Map();
  const st = new Set(stock_().map(r => String(r[0]).trim())), us = new Set(usedStock_().map(r => String(r[0]).trim()));
  rows_('sold').forEach(r => { const u = String(r[0]).trim(); if (u && !so.has(u)) so.set(u, r); });
  rows_('bad').forEach(r => bad.set(String(r[0]).trim(), r));
  return { ok: true, list: list.map(u => so.has(u) ? { u: u, w: 'sold', c: so.get(u)[1], o: so.get(u)[3] } : st.has(u) ? { u: u, w: 'stock' } : us.has(u) ? { u: u, w: 'used' } : bad.has(u) ? { u: u, w: 'bad', c: bad.get(u)[1], o: bad.get(u)[2] } : { u: u, w: 'none' }) };
}

// ---------- RETURNS & REPLACEMENTS ----------
const parseUids_ = a => Array.from(new Set((Array.isArray(a) ? a : String(a || '').split(/[\r\n,;\s]+/)).map(x => String(x).trim()).filter(Boolean)));

// A customer gives IDs back: they leave Sold and the customer's order, and go back into stock.
// Normal orders go back to the top (still old), Fresh orders go to the end (still fresh).
function returnMany_(arr) {
  const list = parseUids_(arr);
  if (!list.length) return { ok: false, error: 'No UIDs found' };
  const so = rows_('sold'), sales = rows_('sales'), idx = new Map(), sIdx = new Map();
  so.forEach((r, i) => { const u = String(r[0]).trim(); if (u && !idx.has(u)) idx.set(u, i); });
  sales.forEach((r, i) => sIdx.set(String(r[0]), i));
  const gone = new Set(), top = [], end = [], log = [], done = [], missing = [], perSale = new Map(), now = new Date();
  list.forEach(u => {
    if (!idx.has(u)) { missing.push(u); return; }
    const i = idx.get(u), r = so[i], k = sIdx.get(String(r[3])), fresh = k !== undefined && freshUid_(sales[k], u);
    (fresh ? end : top).push([u, String(r[4] || ''), now, String(r[5] || ''), String(r[6] || '')]);
    log.push([u, r[1], r[3], now]);
    done.push({ uid: u, customer: r[1], order: r[3] });
    gone.add(i);
    if (k !== undefined) { if (!perSale.has(k)) perSale.set(k, new Set()); perSale.get(k).add(u); }
  });
  if (!done.length) return { ok: true, done, missing, stats: stats_() };
  // Stock first, then Sold: a crash in between can only leave a harmless duplicate, never a lost ID.
  rewrite_('stock', top.concat(stock_(), end));
  rewrite_('sold', so.filter((r, i) => !gone.has(i)));
  push_('returns', log);
  const sh = sh_('sales');
  perSale.forEach((set, k) => {
    const left = String(sales[k][6]).split('\n').filter(x => x && !set.has(x.trim())), rate = Number(sales[k][4]) || 0;
    sh.getRange(k + 2, 4).setValue(left.length);
    sh.getRange(k + 2, 6).setValue(rate * left.length);
    sh.getRange(k + 2, 7).setValue(left.join('\n'));
    const mm = String(sales[k][7] || '');
    if (mm.indexOf('Mix:') === 0) { const fr = Array.from(set).filter(x => freshUid_(sales[k], x)).length; sh.getRange(k + 2, 8).setValue('Mix:' + Math.max(0, (Number(mm.slice(4)) || 0) - fr)); }   // fewer fresh IDs left in the order
    if (!left.length) sh.getRange(k + 2, 9).setValue('Undone');   // whole order came back
  });
  return { ok: true, done, missing, stats: stats_() };
}

// IDs that do not log in: each is moved to Bad and the customer gets a new ID
// (same category first, else any; Fresh orders get the freshest ID).
function replaceMany_(arr) {
  const list = parseUids_(arr);
  if (!list.length) return { ok: false, error: 'No UIDs found' };
  const so = rows_('sold'), sales = rows_('sales'), idx = new Map(), sIdx = new Map(), pool = stock_();
  so.forEach((r, i) => { const u = String(r[0]).trim(); if (u && !idx.has(u)) idx.set(u, i); });
  sales.forEach((r, i) => sIdx.set(String(r[0]), i));
  const done = [], missing = [], noStock = [], badRows = [], picks = [], swaps = new Map(), now = new Date();
  list.forEach(u => {
    if (!idx.has(u)) { missing.push(u); return; }
    if (!pool.length) { noStock.push(u); return; }
    const i = idx.get(u), old = so[i], k = sIdx.get(String(old[3])), fresh = k !== undefined && freshUid_(sales[k], u);
    const code = String(old[4] || '').trim() || 'XX';
    const oldF = String(old[6] || ''), same = pool.filter(r => catOf_(r) === code), sameF = same.filter(r => String(r[4] || '') === oldF), from = sameF.length ? sameF : (same.length ? same : pool);
    const pick = fresh ? from[from.length - 1] : from[0], nu = String(pick[0]).trim();
    pool.splice(pool.indexOf(pick), 1);
    badRows.push([u, old[1], old[3], now]);
    so[i] = [nu, old[1], old[2], old[3], String(pick[1] || ''), String(pick[3] || ''), String(pick[4] || '')];
    picks.push(pick);
    if (k !== undefined) { if (!swaps.has(k)) swaps.set(k, new Map()); swaps.get(k).set(u, nu); }
    done.push({ old: u, nu: nu, customer: old[1], order: old[3] });
  });
  if (!done.length) return { ok: true, done, missing, noStock, stats: stats_() };
  // Sold first (the new IDs are hidden from stock right away), then Sales, then Stock last.
  push_('bad', badRows);
  rewrite_('sold', so);
  const sh = sh_('sales');
  swaps.forEach((m, k) => sh.getRange(k + 2, 7).setValue(String(sales[k][6]).split('\n').map(x => m.has(x.trim()) ? m.get(x.trim()) : x).join('\n')));
  rewrite_('stock', pool);
  return { ok: true, done, missing, noStock, x: xOf_(picks), stats: stats_() };
}

// Save one password on the given IDs, wherever they are now (Stock column D and/or Sold column F).
function setPass_(arr, pass) {
  const list = parseUids_(arr), p = String(pass == null ? '' : pass).trim();
  if (!list.length) return { ok: false, error: 'No UIDs found' };
  if (!p) return { ok: false, error: 'Enter a password' };
  const set = new Set(list), hit = new Set();
  const st = rows_('stock'); let c1 = false;
  st.forEach(r => { const u = String(r[0]).trim(); if (set.has(u)) { r[3] = p; hit.add(u); c1 = true; } });
  const so = rows_('sold'); let c2 = false;
  so.forEach(r => { const u = String(r[0]).trim(); if (set.has(u)) { r[5] = p; hit.add(u); c2 = true; } });
  if (c2) rewrite_('sold', so);
  if (c1) rewrite_('stock', st);
  return { ok: true, saved: hit.size, missing: list.filter(u => !hit.has(u)), stats: stats_() };
}

function find_(uid) {
  uid = String(uid || '').trim();
  if (!uid) return { ok: false, error: 'Enter a UID' };
  const tz = Session.getScriptTimeZone(), fmt = d => d ? Utilities.formatDate(new Date(d), tz, 'dd MMM yyyy, hh:mm a') : '';
  let r = rows_('sold').find(x => String(x[0]).trim() === uid);
  if (r) return { ok: true, where: 'sold', customer: r[1], date: fmt(r[2]), order: r[3], pass: String(r[5] || '') };
  r = stock_().find(x => String(x[0]).trim() === uid);
  if (r) return { ok: true, where: 'stock', date: fmt(r[2]), pass: String(r[3] || '') };
  r = usedStock_().find(x => String(x[0]).trim() === uid);
  if (r) return { ok: true, where: 'used', date: fmt(r[2]), pass: String(r[3] || '') };
  const uo = rows_('usales');
  for (let i = uo.length - 1; i >= 0; i--) {   // newest used order first
    if (uo[i][7] === 'Undone') continue;
    const ls = String(uo[i][6]).split('\n');
    for (let k = 0; k < ls.length; k++) { const q = ls[k].indexOf('|'), u = (q < 0 ? ls[k] : ls[k].slice(0, q)).trim();
      if (u === uid) return { ok: true, where: 'usold', customer: uo[i][2], date: fmt(uo[i][1]), order: uo[i][0], pass: q < 0 ? '' : ls[k].slice(q + 1) }; }
  }
  r = rows_('bad').find(x => String(x[0]).trim() === uid);
  if (r) return { ok: true, where: 'bad', customer: r[1], order: r[2], date: fmt(r[3]) };
  return { ok: true, where: 'none' };
}

function customers_(q) {   // src: main (default), used, or all
  const tz = Session.getScriptTimeZone(), m = {}, rg = monthRange_(q && q.month), src = q && q.src;
  const srcs = []; if (src !== 'used') srcs.push([rows_('sales'), 8]); if (src === 'used' || src === 'all') srcs.push([rows_('usales'), 7]);
  srcs.forEach(([rows, si]) => rows.forEach(r => {
    if (r[si] === 'Undone') return;
    if (rg) { const t = new Date(r[1]).getTime(); if (t < rg[0] || t >= rg[1]) return; }
    const c = m[r[2]] = m[r[2]] || { name: r[2], orders: 0, qty: 0, amount: 0, last: 0 };
    c.orders++; c.qty += Number(r[3]) || 0; c.amount += Number(r[5]) || 0; c.last = Math.max(c.last, new Date(r[1]).getTime());
  }));
  return Object.keys(m).map(k => m[k]).sort((a, b) => b.amount - a.amount || b.qty - a.qty)
    .map(c => (c.last = Utilities.formatDate(new Date(c.last), tz, 'dd MMM yyyy'), c));
}

function history_(q) {
  const tz = Session.getScriptTimeZone();
  const from = q.from ? new Date(q.from + 'T00:00:00') : null, to = q.to ? new Date(q.to + 'T23:59:59') : null;
  const cu = String(q.customer || '').toLowerCase();
  return rows_('sales').reverse().filter(r => {
    const d = new Date(r[1]);
    return (!from || d >= from) && (!to || d <= to) && (!cu || String(r[2]).toLowerCase().indexOf(cu) >= 0);
  }).slice(0, 200).map(r => ({ order: r[0], date: Utilities.formatDate(new Date(r[1]), tz, 'dd MMM yyyy, hh:mm a'),
    customer: r[2], qty: r[3], rate: r[4], amount: r[5], uids: String(r[6]).split('\n'), mode: r[7], status: r[8] }));
}

// ---------- OFFLINE SYNC ----------
// The app queues sales/stock-adds while offline and sends them here when internet is back.
// Each operation has a unique id (saved in the Ops tab AND on the Sales row), so a repeat never applies twice.
function sync_(ops, sig) {
  const has = !!(ops && ops.length);
  if (!has && sig && sig === sig_()) return { ok: true, same: true };   // nothing changed: skip reading all the sheets
  const done = {};
  if (has) {
    rows_('ops').forEach(r => done[String(r[0])] = r[1]);
    rows_('sales').forEach(r => { if (r[9]) done[String(r[9])] = r[0]; });
  }
  const res = []; let before = null, beforeC = null;
  (ops || []).forEach(op => {
    const id = String(op.id);
    if (id in done) { res.push({ id, ok: true, order: done[id], dup: true }); return; }
    let r;
    try {
      if (ROLE_ !== 'owner' && op.t !== 'sell') r = { ok: false, error: 'Not allowed with the staff PIN' };
      else if (op.t === 'add') {
        const ents = (op.uids || []).map(u => { const x = (op.xs && op.xs[u]) || []; return [u, (op.pws && op.pws[u]) || '', x[0] || '', x[1] || '']; });
        r = op.used ? usedAddEntries_(ents, op.cat, op.flags, op.bad, op.sup) : addEntries_(ents, op.cat, op.flags, op.bad, op.sup);   // op.used = into the Used stock
      }
      else if (op.t === 'sell') { if (before === null) { const s0 = stock_(); before = s0.length; beforeC = catCounts_(s0); } r = sellOp_(op); }
      else r = { ok: false, error: 'Unknown operation' };
    } catch (e) { r = { ok: false, error: String(e.message || e) }; }
    delete r.stats;
    res.push(Object.assign({ id }, r));
    if (r.ok) {
      push_('ops', [[id, r.order || 0]]); done[id] = r.order || 0;   // log right away
      audit_(op.t === 'sell' ? 'sell' : (op.used ? 'usedadd' : 'add'), (op.t === 'sell' ? 'Order #' + r.order + ', ' + op.customer + ', ' + (r.uids || []).length + ' IDs, ' + ((Number(op.rate) || 0) * (r.uids || []).length) : (r.added || 0) + ' added' + (op.used ? ' (used)' : '')) + (ROLE_ === 'owner' ? '' : ' [staff]'));
    }
  });
  if (has) bump_();
  SpreadsheetApp.flush();
  const snap = snap_();
  if (before !== null) { lowCheck_(before, snap.stock.length); catLowCheck_(beforeC, catCounts_(stock_())); }
  return { ok: true, res, snap, sig: sig_() };
}

// Sell the exact IDs the phone handed out. If one was taken meanwhile (e.g. another device), swap it for a free one
// (from the same category the phone asked for).
function sellOp_(op) {
  const fresh = op.mode === 'Fresh', mix = op.mode === 'Mix', st = stock_(), want = op.uids || [], qty = want.length;
  const rate = (op.rate === '' || op.rate == null) ? 0 : Number(op.rate);
  if (!String(op.customer || '').trim() || !qty) return { ok: false, error: 'Bad sale' };
  if (qty > MAX_QTY) return { ok: false, error: 'Maximum ' + MAX_QTY + ' IDs per order' };
  if (!Number.isFinite(rate) || rate < 0 || rate > 1000000000) return { ok: false, error: 'Rate must be a valid non-negative amount' };
  const key = r => String(r[0]).trim(), by = {};
  st.forEach(r => by[key(r)] = r);
  let picked;
  if (mix) {   // keep the phone's old / fresh split; if an ID was taken meanwhile, swap it for the oldest (old part) or the freshest (fresh part) free one
    const F = mixF_(qty, op.freshN), oldW = want.slice(0, qty - F), frW = want.slice(qty - F);
    const oldP = oldW.filter(u => by[u]).map(u => by[u]), frP = frW.filter(u => by[u]).map(u => by[u]);
    const have = new Set(oldP.concat(frP).map(key)), cand = st.filter(r => !have.has(key(r)) && poolMatch_(r, sel_(op)));
    const needOld = oldW.length - oldP.length, needFr = frW.length - frP.length;
    if (cand.length < needOld + needFr) return { ok: false, error: 'Not enough stock for ' + op.customer };
    const addOld = cand.slice(0, needOld), rem = cand.slice(needOld), addFr = needFr ? rem.slice(rem.length - needFr) : [];
    picked = addOld.concat(oldP, frP, addFr);
  } else {
    picked = want.filter(u => by[u]).map(u => by[u]);
    const used = new Set(picked.map(key));
    const extra = (fresh ? st.slice().reverse() : st).filter(r => !used.has(key(r)) && poolMatch_(r, sel_(op))).slice(0, qty - picked.length);
    if (picked.length + extra.length < qty) return { ok: false, error: 'Not enough stock for ' + op.customer };
    picked = picked.concat(extra);
  }
  const take = new Set(picked.map(key)), rest = st.filter(r => !take.has(key(r)));
  const when = new Date(op.date || Date.now());
  const r = commitSale_(picked, rest, safe_(op.customer).slice(0, 60), when, rate, mix ? 'Mix:' + mixF_(qty, op.freshN) : fresh, String(op.id));
  return { ok: true, order: r.order, uids: r.uids, x: xOf_(picked) };
}

function snap_() {
  const so = rows_('sold'), st = stock_(so), tags = {}, pw = {}, fl = {};
  st.forEach(r => { const c = catOf_(r); if (c !== 'XX') tags[String(r[0]).trim()] = c; });
  st.forEach(r => { if (r[3]) pw[String(r[0]).trim()] = String(r[3]); });
  st.forEach(r => { if (r[4]) fl[String(r[0]).trim()] = String(r[4]); });
  so.forEach(r => { if (r[5]) pw[String(r[0]).trim()] = String(r[5]); if (r[6]) fl[String(r[0]).trim()] = String(r[6]); });
  return {
    stock: st.map(r => String(r[0]).trim()),
    uav: usedStock_().length,   // Used stock count, shown in the app header next to the Main stock
    ver: VERSION,
    defPin: isDefaultPin_(),
    role: ROLE_,
    tags: tags,
    pw: pw,
    fl: fl,
    sales: rows_('sales').map(r => ({ order: r[0], date: new Date(r[1]).getTime(), customer: r[2], qty: r[3], rate: ROLE_ === 'owner' ? r[4] : 0,
      amount: ROLE_ === 'owner' ? r[5] : 0, uids: String(r[6]).split('\n'), mode: r[7], status: r[8] })),
    bad: rows_('bad').map(r => [String(r[0]), r[1], r[2]])
  };
}

// ---------- PAGE (HTML) ----------
const HTML = String.raw`<!DOCTYPE html>
<html lang="en">
<head>
    <base target="_top">
    <meta name="theme-color" content="#F3F5FA" media="(prefers-color-scheme: light)">
    <meta name="theme-color" content="#080D18" media="(prefers-color-scheme: dark)">
    <meta name="color-scheme" content="light dark">
    <meta charset="utf-8">
    <title>FB IDs Vault</title>
    <meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
    <link rel="manifest" href="./manifest.webmanifest">
    <meta name="apple-mobile-web-app-capable" content="yes">
    <meta name="apple-mobile-web-app-status-bar-style" content="black-translucent">
    <link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap" rel="stylesheet">
    <style>
        :root{--bg:#F1F4F9;--surface:#fff;--ink:#0F172A;--muted:#64748B;--line:#E2E8F0;--brand:#2447F5;--brand-d:#1A35C4;--brand-soft:#E8EDFF;--ok:#0E9F6E;--ok-soft:#DDF5EC;--warn:#C2410C;--warn-soft:#FFE9DC;--bad:#D92D4A;--side:#0B1222;--r:16px;--r-sm:10px}
        @media(prefers-color-scheme:dark){:root{--bg:#0A101C;--surface:#121A2B;--ink:#E8EDF7;--muted:#8C98B2;--line:#1F2B44;--brand:#5B78FF;--brand-d:#7B93FF;--brand-soft:#18234A;--ok-soft:#0F2E24;--warn-soft:#3A1F10;--side:#070C17}}
        *{box-sizing:border-box;margin:0}
        html,body{background:var(--bg);color:var(--ink);font:15px/1.5 'Plus Jakarta Sans',system-ui,-apple-system,'Segoe UI',Roboto,sans-serif;-webkit-text-size-adjust:100%}
        button,input,textarea{font:inherit;color:inherit}
        :focus-visible{outline:3px solid var(--brand);outline-offset:2px}
        .hidden{display:none!important}
        .ic{width:20px;height:20px;fill:none;stroke:currentColor;stroke-width:2;stroke-linecap:round;stroke-linejoin:round;flex:none}
        .logo{width:40px;height:40px;border-radius:12px;background:linear-gradient(135deg,#4F6BFF,#2447F5);display:grid;place-items:center;color:#fff;flex:none}

        /* Login */
        #login{min-height:100vh;display:grid;place-items:center;padding:20px}
        .login-card{width:100%;max-width:380px;background:var(--surface);border:1px solid var(--line);border-radius:22px;padding:32px 26px;box-shadow:0 20px 50px -20px rgba(17,27,43,.25)}
        .login-card .logo{width:52px;height:52px;margin-bottom:18px}
        .login-card h1{font-size:24px;font-weight:800;letter-spacing:-.02em}
        .login-card p{color:var(--muted);margin:4px 0 22px}

        /* Shell */
        .shell{display:flex;min-height:100vh}
        .side{width:240px;background:var(--side);color:#CBD5E8;padding:20px 14px;display:flex;flex-direction:column;gap:6px;position:sticky;top:0;height:100vh;flex:none}
        .brand{display:flex;align-items:center;gap:10px;color:#fff;font-weight:800;font-size:18px;padding:0 8px 18px}
        .nav{display:flex;flex-direction:column;gap:4px;flex:1}
        .nav button{display:flex;align-items:center;gap:12px;border:0;background:transparent;color:inherit;padding:11px 12px;border-radius:12px;font-weight:600;cursor:pointer;text-align:left}
        .nav button:hover{background:rgba(255,255,255,.07)}
        .nav button.on{background:var(--brand);color:#fff}
        .nav button[data-t=sec]{margin-top:auto}
        .sfoot{background:rgba(255,255,255,.06);border-radius:14px;padding:14px;font-size:12.5px}
        .sfoot b{display:block;color:#fff;font-size:22px;font-weight:800}
        .sfoot .meter{background:rgba(255,255,255,.12);margin-top:8px}
        .content{flex:1;min-width:0}
        .top{display:flex;align-items:center;gap:12px;padding:18px 28px;position:sticky;top:0;z-index:5;background:color-mix(in srgb,var(--bg) 88%,transparent);backdrop-filter:blur(10px);border-bottom:1px solid var(--line)}
        .top>div{flex:1}
        .top>.mlogo{flex:none;width:34px;height:34px;border-radius:10px}
        .top>.mlogo .ic{width:18px;height:18px}
        .top h1{font-size:22px;font-weight:800;letter-spacing:-.02em;line-height:1.2}
        .top p{color:var(--muted);font-size:13.5px}
        .pill{font-size:12.5px;font-weight:700;padding:7px 13px;border-radius:99px;background:var(--ok-soft);color:var(--ok);white-space:nowrap}
        .pill.low{background:var(--warn-soft);color:var(--warn)}
        .icbtn{width:42px;height:42px;border-radius:12px;border:1px solid var(--line);background:var(--surface);display:grid;place-items:center;cursor:pointer;color:var(--muted)}
        .icbtn:hover{color:var(--brand);border-color:var(--brand)}
        main{padding:24px 28px;max-width:1240px;display:grid;gap:20px}
        .g2{display:grid;grid-template-columns:1.5fr 1fr;gap:20px;align-items:start}
        .stack{display:grid;gap:20px}
        @media(max-width:860px){
          .shell{display:block}
          .side{position:fixed;top:auto;bottom:0;left:0;right:0;width:auto;height:auto;flex-direction:row;padding:8px 8px calc(8px + env(safe-area-inset-bottom));z-index:10}
          .brand,.sfoot{display:none}
          .nav{flex-direction:row;justify-content:space-around}
          .nav button[data-t=sec]{margin:0}
          .nav button{padding:11px 14px}
          .nav button span{display:none}.nav button.on span{display:block;font-size:13px}
          .top{padding:14px 16px}.top h1{font-size:19px}
          main{padding:16px 16px 96px}.g2{grid-template-columns:1fr}
        }

        /* KPIs */
        .kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:14px}
        @media(max-width:860px){.kpis{grid-template-columns:repeat(2,1fr)}}
        .kpi{background:var(--surface);border:1px solid var(--line);border-radius:var(--r);padding:16px;display:flex;gap:12px;align-items:center;min-width:0}
        .kic{width:42px;height:42px;border-radius:12px;display:grid;place-items:center;background:var(--brand-soft);color:var(--brand);flex:none}
        .kpi.ok .kic{background:var(--ok-soft);color:var(--ok)}
        .kpi span{font-size:12.5px;color:var(--muted);font-weight:600;display:block}
        .kpi b{font-size:24px;font-weight:800;letter-spacing:-.02em;line-height:1.2}
        .kpi.main{background:linear-gradient(135deg,#3A5BFF,#1A35C4);border:0;color:#fff}
        .kpi.main .kic{background:rgba(255,255,255,.18);color:#fff}
        .kpi.main span{color:#fff;opacity:.85}
        .kpi.main.low{background:linear-gradient(135deg,#EA6A1F,#C2410C)}

        /* Cards + forms */
        .card{background:var(--surface);border:1px solid var(--line);border-radius:var(--r);padding:22px}
        .card h3{font-size:17px;font-weight:700;letter-spacing:-.01em}
        .card .sub{color:var(--muted);font-size:13.5px;margin:2px 0 18px}
        label{display:block;font-size:13px;font-weight:600;margin:0 0 6px}
        .field{margin-bottom:14px}
        input,textarea,select{width:100%;background:var(--bg);border:1.5px solid var(--line);border-radius:var(--r-sm);padding:13px 14px;font-size:16px;transition:border-color .15s,background .15s}
        input:focus,textarea:focus{outline:none;border-color:var(--brand);background:var(--surface)}
        textarea{min-height:200px;resize:vertical;font-family:ui-monospace,Consolas,monospace;font-size:14px}
        .row3{display:grid;grid-template-columns:1fr;gap:14px}
        @media(min-width:520px){.row3{grid-template-columns:1.6fr 1fr 1fr}}
        .row{display:grid;grid-template-columns:1fr;gap:14px}
        @media(min-width:520px){.row{grid-template-columns:1.6fr 1fr}}
        .pw{position:relative}.pw input{padding-right:50px}
        .eye{position:absolute;right:6px;top:50%;transform:translateY(-50%);border:0;background:transparent;width:38px;height:38px;display:grid;place-items:center;color:var(--muted);cursor:pointer;border-radius:8px}
        .eye:hover{color:var(--brand)}
        .seg{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:14px}
        .seg button{display:grid;grid-template-columns:auto 1fr;column-gap:10px;align-items:center;text-align:left;padding:12px 14px;border:1.5px solid var(--line);background:var(--bg);border-radius:var(--r-sm);cursor:pointer;color:var(--muted)}
        .seg .ic{grid-row:span 2}.seg small{font-size:12px}.seg b{color:var(--ink)}
        .seg button.on{border-color:var(--brand);background:var(--brand-soft);color:var(--brand)}
        .chips{display:flex;gap:8px;flex-wrap:wrap;margin:-4px 0 16px;align-items:center}
        .chip{border:1.5px solid var(--line);background:transparent;border-radius:99px;padding:6px 14px;font-weight:600;font-size:13.5px;cursor:pointer;color:var(--muted)}
        .chip:hover{border-color:var(--brand);color:var(--brand)}
        .tot{margin-left:auto;font-weight:700;color:var(--ok)}
        .btn{display:inline-flex;align-items:center;justify-content:center;gap:8px;border:0;border-radius:var(--r-sm);padding:14px 20px;font-weight:700;cursor:pointer;background:var(--brand);color:#fff;width:100%;transition:background .15s,transform .05s}
        .btn:hover{background:var(--brand-d)}.btn:active{transform:scale(.98)}.btn:disabled{opacity:.55;cursor:wait}
        .btn.ghost{background:var(--brand-soft);color:var(--brand)}.btn.ghost:hover{background:var(--line)}
        .btn.sm{width:auto;padding:9px 14px;font-size:13.5px}.btn.sm .ic{width:16px;height:16px}
        .err{color:var(--bad);font-size:13.5px;font-weight:600;margin-top:10px;min-height:18px}

        /* Meter + chart */
        .meter{height:10px;border-radius:99px;background:var(--bg);overflow:hidden}
        .meter i{display:block;height:100%;width:0;background:var(--ok);border-radius:99px;transition:width .5s}
        .meter.low i{background:var(--warn)}
        .bars{display:flex;align-items:flex-end;gap:10px;height:170px}
        .bar{flex:1;display:flex;flex-direction:column;justify-content:flex-end;align-items:center;height:100%;gap:4px;font-size:12px;color:var(--muted)}
        .bar i{width:100%;max-width:34px;background:linear-gradient(var(--brand),var(--brand-d));border-radius:8px 8px 4px 4px;min-height:4px}
        .bar em{font-style:normal;font-weight:700;color:var(--ink)}

        /* Results + lists */
        .result{border:1.5px solid var(--ok);background:var(--ok-soft);border-radius:var(--r);padding:18px;margin-top:18px}
        .result-head{display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:12px}
        .acts{display:flex;gap:8px;flex-wrap:wrap}
        .uids{background:var(--surface);border:1px solid var(--line);border-radius:var(--r-sm);padding:12px 14px;max-height:260px;overflow:auto;font-family:ui-monospace,Consolas,monospace;font-size:13.5px;white-space:pre;-webkit-user-select:all;user-select:all}
        .filters{display:grid;grid-template-columns:1fr;gap:10px;margin-bottom:16px}
        @media(min-width:700px){.filters{grid-template-columns:1fr 1fr 1.4fr auto auto}}
        .hist{display:grid;gap:10px}
        .h-item{border:1px solid var(--line);border-radius:var(--r-sm);padding:12px 14px;display:flex;align-items:center;gap:12px;flex-wrap:wrap}
        .h-item.undone{opacity:.5}
        .h-item .who{flex:1;min-width:140px}.h-item .who b{display:block}.h-item .who span{font-size:12.5px;color:var(--muted)}
        .qty{font-weight:800;background:var(--brand-soft);color:var(--brand);border-radius:8px;padding:4px 10px;font-size:14px}
        .tag{font-size:11.5px;font-weight:700;padding:3px 8px;border-radius:99px;background:var(--warn-soft);color:var(--warn)}
        .found{border:1.5px solid var(--line);border-radius:var(--r);padding:16px;margin-top:16px}
        .empty{color:var(--muted);text-align:center;padding:22px 0}
        .toast{position:fixed;left:50%;bottom:calc(90px + env(safe-area-inset-bottom));transform:translate(-50%,30px);background:var(--ink);color:var(--bg);padding:11px 18px;border-radius:99px;font-weight:600;font-size:14px;opacity:0;pointer-events:none;transition:.25s;z-index:20}
        .toast.show{opacity:1;transform:translate(-50%,0)}
        @media(min-width:861px){.toast{bottom:28px}}
        @media(prefers-reduced-motion:reduce){*{transition:none!important}}

        /* ===== PRO THEME (overrides) ===== */
        :root{--bg:#F3F5FA;--surface:#fff;--ink:#0B1220;--muted:#667085;--line:#E6EAF2;--brand:#2F54F5;--brand-d:#1E3BD0;--brand-soft:#EAEFFF;--side:#0A1020;--r:20px;--r-sm:14px;--sh:0 1px 2px rgba(16,24,40,.04),0 8px 24px -12px rgba(16,24,40,.12)}
        @media(prefers-color-scheme:dark){:root{--bg:#080D18;--surface:#101828;--ink:#EEF2FA;--muted:#93A0BA;--line:#1C2740;--brand:#6580FF;--brand-d:#86A0FF;--brand-soft:#16224A;--side:#0A1020;--sh:0 1px 0 rgba(255,255,255,.03) inset,0 10px 30px -14px rgba(0,0,0,.6)}}
        html,body{background:var(--bg);letter-spacing:-.005em}
        body{-webkit-tap-highlight-color:transparent}
        .card,.kpi{box-shadow:var(--sh);border-color:var(--line)}
        .card{padding:24px}
        .card h3{font-size:18px}
        .top{padding:16px 28px;background:color-mix(in srgb,var(--bg) 82%,transparent);backdrop-filter:blur(16px) saturate(1.4)}
        .top h1{font-size:24px}
        .pill{border:1px solid color-mix(in srgb,currentColor 20%,transparent);display:inline-flex;align-items:center;gap:7px}
        .pill::before{content:"";width:8px;height:8px;border-radius:50%;background:currentColor}
        .icbtn{box-shadow:var(--sh)}
        .mlogo{display:none;width:38px;height:38px;border-radius:12px}
        /* sidebar */
        .side{background:linear-gradient(180deg,#0C1328,#070B17);width:252px;padding:22px 14px}
        .brand{font-size:19px;letter-spacing:-.02em;padding-bottom:22px}
        .nav button{padding:12px 14px;border-radius:14px;color:#A9B6D3;transition:background .15s,color .15s}
        .nav button:hover{color:#fff}
        .nav button.on{background:linear-gradient(135deg,#4767FF,#2442D9);color:#fff;box-shadow:0 8px 20px -8px rgba(47,84,245,.8)}
        .sfoot{background:rgba(255,255,255,.05);border:1px solid rgba(255,255,255,.07);border-radius:16px}
        /* KPIs */
        .kpis{gap:14px}
        .kpi{padding:18px;border-radius:var(--r);transition:transform .15s}
        .kpi:hover{transform:translateY(-2px)}
        .kpi b{font-size:26px}
        .kic{width:44px;height:44px;border-radius:14px}
        .kpi.main{position:relative;overflow:hidden;box-shadow:0 14px 30px -14px rgba(36,71,245,.7)}
        .kpi.main::after{content:"";position:absolute;right:-30px;top:-40px;width:130px;height:130px;border-radius:50%;background:rgba(255,255,255,.12)}
        .kpi.main b{font-size:32px}
        /* forms */
        input,textarea,select{background:color-mix(in srgb,var(--bg) 70%,var(--surface));border:1.5px solid var(--line);border-radius:var(--r-sm);padding:14px 15px}
        input:focus,textarea:focus{border-color:var(--brand);box-shadow:0 0 0 4px color-mix(in srgb,var(--brand) 18%,transparent)}
        label{font-size:12.5px;text-transform:uppercase;letter-spacing:.04em;color:var(--muted)}
        .btn{border-radius:var(--r-sm);padding:15px 20px;background:linear-gradient(135deg,#4767FF,#2442D9);box-shadow:0 10px 22px -10px rgba(47,84,245,.8)}
        .btn:hover{background:linear-gradient(135deg,#5876FF,#2E4DE6)}
        .btn.ghost{background:var(--brand-soft);color:var(--brand);box-shadow:none}
        .btn.sm{padding:10px 15px;border-radius:12px}
        .seg button{border-radius:var(--r-sm);padding:14px;transition:all .15s}
        .seg button.on{box-shadow:0 0 0 3px color-mix(in srgb,var(--brand) 16%,transparent)}
        .chip{background:var(--surface);padding:8px 16px}
        .chip:active{transform:scale(.96)}
        /* results + lists */
        .result{border-radius:var(--r);background:linear-gradient(180deg,var(--ok-soft),transparent 140%)}
        .uids{border-radius:var(--r-sm);line-height:1.7}
        .h-item{border-radius:var(--r-sm);padding:14px 16px;background:var(--surface);transition:border-color .15s}
        .h-item:hover{border-color:var(--brand)}
        .qty{border-radius:10px;padding:5px 11px}
        .bar i{background:linear-gradient(180deg,#6A85FF,#2442D9);border-radius:10px 10px 4px 4px}
        .meter{height:12px}
        .found{border-radius:var(--r);background:var(--bg)}
        /* login */
        #login{background:radial-gradient(900px 500px at 50% -10%,color-mix(in srgb,var(--brand) 28%,transparent),transparent 70%),var(--bg)}
        .login-card{border-radius:28px;padding:38px 28px;box-shadow:0 30px 70px -30px rgba(16,24,40,.45)}
        .login-card .logo{width:60px;height:60px;border-radius:18px;box-shadow:0 14px 28px -10px rgba(47,84,245,.8)}
        .login-card h1{font-size:28px}
        /* motion */
        [data-tab]:not(.hidden){animation:up .28s ease both}
        @keyframes up{from{opacity:0;transform:translateY(8px)}to{opacity:1;transform:none}}
        /* mobile */
        @media(max-width:860px){
          .mlogo{display:grid}
          .top{padding:12px 16px calc(12px)}
          .top h1{font-size:20px}.top p{font-size:12.5px}
          .pill{font-size:11.5px;padding:6px 10px}
          .side{left:12px;right:12px;bottom:calc(10px + env(safe-area-inset-bottom));width:auto;border-radius:24px;padding:8px;background:rgba(10,16,32,.94);backdrop-filter:blur(16px);box-shadow:0 18px 40px -12px rgba(0,0,0,.55);border:1px solid rgba(255,255,255,.08)}
          .nav button{padding:11px 13px;border-radius:16px;gap:8px}
          .nav button.on span{font-size:13px;font-weight:700}
          main{padding:14px 14px 118px;gap:16px}
          .kpis{grid-template-columns:repeat(2,1fr);gap:10px}
          .kpi.main{grid-column:1/-1;padding:20px}
          .kpi{padding:14px;gap:10px}.kpi b{font-size:21px}.kic{width:38px;height:38px;border-radius:12px}
          .card{padding:18px;border-radius:22px}
          .toast{bottom:calc(104px + env(safe-area-inset-bottom))}
        }
        @media(prefers-reduced-motion:reduce){[data-tab]{animation:none!important}.kpi:hover{transform:none}}

        /* ===== COMPACT ===== */
        :root{--r:16px;--r-sm:11px}
        html,body{font-size:14px;line-height:1.45}
        main{padding:16px 20px;gap:14px;max-width:1180px}
        .g2,.stack{gap:14px}
        .top{padding:10px 20px}
        .top h1{font-size:20px}.top p{font-size:12px}
        .icbtn{width:36px;height:36px;border-radius:11px}
        .pill{font-size:11.5px;padding:5px 11px}
        .side{width:216px;padding:16px 10px;gap:4px}
        .brand{font-size:17px;padding:0 8px 14px}
        .logo{width:34px;height:34px;border-radius:10px}
        .nav{gap:2px}
        .nav button{padding:9px 12px;font-size:13.5px;border-radius:11px;gap:10px}
        .nav .ic{width:18px;height:18px}
        .sfoot{padding:11px 12px;font-size:11.5px}.sfoot b{font-size:19px}
        .kpis{gap:10px}
        .kpi{padding:11px 13px;gap:10px;border-radius:14px}
        .kpi:hover{transform:none}
        .kic{width:34px;height:34px;border-radius:10px}
        .kic .ic{width:17px;height:17px}
        .kpi span{font-size:11.5px}
        .kpi b{font-size:19px}
        .kpi.main b{font-size:24px}
        .kpi.main::after{width:90px;height:90px;right:-20px;top:-30px}
        .card{padding:16px;border-radius:16px}
        .card h3{font-size:15.5px}
        .card .sub{font-size:12.5px;margin:1px 0 12px}
        label{font-size:11px;margin-bottom:5px}
        .field{margin-bottom:10px}
        input,textarea,select{padding:10px 12px;font-size:15px}
        textarea{min-height:150px;font-size:13px}
        .row3,.row{gap:10px}
        .btn{padding:11px 16px;font-size:14px}
        .btn.sm{padding:7px 12px;font-size:12.5px}
        .btn.sm .ic{width:15px;height:15px}
        .seg{gap:8px;margin-bottom:10px}
        .seg button{padding:9px 12px}.seg small{font-size:11px}
        .chips{gap:6px;margin:-2px 0 12px}
        .chip{padding:5px 13px;font-size:12.5px}
        .result{padding:12px;margin-top:12px}
        .uids{padding:9px 12px;font-size:12.5px;line-height:1.55;max-height:220px}
        .hist{gap:8px}
        .h-item{padding:9px 12px;gap:8px}
        .h-item .who span{font-size:11.5px}
        .qty{font-size:12.5px;padding:3px 9px}
        .filters{gap:8px;margin-bottom:12px}
        .bars{height:130px;gap:8px}
        .bar{font-size:11px}
        .meter{height:9px}
        .found{padding:12px;margin-top:12px}
        .login-card{padding:28px 22px;max-width:340px}
        .login-card .logo{width:50px;height:50px;border-radius:15px;margin-bottom:14px}
        .login-card h1{font-size:24px}
        .login-card p{margin-bottom:16px}
        @media(max-width:860px){
          .mlogo{width:32px;height:32px;border-radius:10px}
          .top{padding:9px 14px}
          .top h1{font-size:18px}
          .side{left:10px;right:10px;bottom:calc(8px + env(safe-area-inset-bottom));padding:5px;border-radius:20px;width:auto}
          .nav button{padding:9px 11px;border-radius:14px}
          .nav button.on span{font-size:12.5px}
          main{padding:10px 12px 84px;gap:12px}
          .kpis{gap:8px}
          .kpi{padding:10px 11px}.kpi b{font-size:17px}.kic{width:30px;height:30px}
          .kpi.main{padding:13px 14px}.kpi.main b{font-size:24px}
          .card{padding:14px;border-radius:16px}
          .toast{bottom:calc(84px + env(safe-area-inset-bottom))}
        }

        /* ===== Menu drawer (replaces bottom bar) ===== */
        .top>.icbtn{display:none}
        .menubtn{border:0;cursor:pointer;padding:0}
        .menubtn:active{transform:scale(.94)}
        .side .logout{display:flex;align-items:center;gap:12px;width:100%;margin-top:10px;border:0;cursor:pointer;background:rgba(255,92,120,.12);color:#FF8DA0;padding:12px 14px;border-radius:14px;font-weight:700;font-size:14.5px;text-align:left}
        .side .logout:hover{background:rgba(255,92,120,.2)}
        .scrim{display:none}
        @media(max-width:860px){
          .scrim{display:block;position:fixed;inset:0;background:rgba(3,7,18,.6);backdrop-filter:blur(2px);z-index:25;opacity:0;pointer-events:none;transition:opacity .25s}
          .menu-open .scrim{opacity:1;pointer-events:auto}
          .shell .side{position:fixed;top:0;bottom:0;left:0;right:auto;width:288px;max-width:84vw;height:100%;flex-direction:column;gap:6px;
            padding:calc(18px + env(safe-area-inset-top)) 14px calc(16px + env(safe-area-inset-bottom));border-radius:0 26px 26px 0;overflow-y:auto;z-index:30;
            background:linear-gradient(180deg,#0C1328,#070B17);box-shadow:24px 0 60px -20px rgba(0,0,0,.7);border:0;
            transform:translateX(-104%);visibility:hidden;transition:transform .28s cubic-bezier(.2,.8,.2,1),visibility 0s .28s}
          .menu-open .side{transform:none;visibility:visible;transition:transform .28s cubic-bezier(.2,.8,.2,1),visibility 0s}
          .shell .brand{display:flex}
          .shell .sfoot{display:block}
          .shell .nav{flex-direction:column;justify-content:flex-start;gap:4px}
          .shell .nav button{padding:13px 14px;font-size:15px;gap:12px;border-radius:14px}
          .shell .nav button[data-t=sec]{margin:0}
          .shell .nav button span,.shell .nav button.on span{display:block;font-size:15px}
          main{padding-bottom:32px!important}
        }
        @media(prefers-reduced-motion:reduce){.shell .side,.scrim{transition:none!important}}

        /* ===== Compact stats ===== */
        .kpis2{display:grid;grid-template-columns:1fr;gap:10px}
        @media(min-width:861px){.kpis2{grid-template-columns:minmax(250px,.8fr) 1.8fr}}
        .hero{position:relative;overflow:hidden;border-radius:var(--r);padding:14px 16px;color:#fff;background:linear-gradient(135deg,#3A5BFF,#1A35C4);box-shadow:0 14px 30px -16px rgba(36,71,245,.7);display:grid;grid-template-columns:1fr auto;gap:8px 14px;align-items:end}
        .hero.low{background:linear-gradient(135deg,#EA6A1F,#C2410C)}
        .hero span{display:block;font-size:12px;font-weight:600;opacity:.85}
        .hero b{display:block;font-size:34px;font-weight:800;letter-spacing:-.03em;line-height:1.05}
        .hero .hr{text-align:right}.hero .hr b{font-size:18px;font-weight:700;letter-spacing:-.01em}
        .hbar{grid-column:1/-1;height:6px;border-radius:99px;background:rgba(255,255,255,.25);overflow:hidden}
        .hbar i{display:block;height:100%;width:0;background:#fff;border-radius:99px;transition:width .5s}
        .sc{background:var(--surface);border:1px solid var(--line);border-radius:var(--r);box-shadow:var(--sh);display:grid;align-content:center}
        .sr{display:grid;grid-template-columns:54px repeat(3,minmax(0,1fr));align-items:center;gap:6px;padding:10px 14px}
        .sr+.sr{border-top:1px solid var(--line)}
        .sl{font-size:11px;font-weight:800;text-transform:uppercase;letter-spacing:.07em}
        .sl.sold{color:var(--brand)}.sl.earn{color:var(--ok)}
        .sr .c b{display:block;font-size:19px;font-weight:800;letter-spacing:-.02em;line-height:1.2;overflow:hidden;text-overflow:ellipsis}
        .sr .c span{display:block;font-size:11.5px;color:var(--muted);font-weight:600}
        @media(max-width:380px){.sr{grid-template-columns:46px repeat(3,minmax(0,1fr));padding:9px 10px;gap:4px}.sr .c b{font-size:17px}.hero b{font-size:30px}}
        /* ===== Saved customer names ===== */
        .nchips{display:flex;gap:8px;overflow-x:auto;padding:0 0 4px;margin:-4px 0 14px;scrollbar-width:none}
        .nchips::-webkit-scrollbar{display:none}
        .nchips:empty{display:none}
        .nchip{flex:none;border:1px solid var(--line);background:var(--bg);color:var(--ink);border-radius:99px;padding:6px 13px;font-size:13px;font-weight:600;cursor:pointer;white-space:nowrap}
        .nchip:hover,.nchip:active{border-color:var(--brand);color:var(--brand)}
        .side .logout.rep{background:rgba(255,255,255,.07);color:#CBD5E8;margin-top:8px}.side .logout.rep:hover{background:rgba(255,255,255,.12)}
        .rfbtn{width:38px;height:38px;border-radius:12px;border:1px solid var(--line);background:var(--surface);color:var(--ink);display:grid;place-items:center;cursor:pointer;flex:none}
        .rfbtn:active{transform:scale(.94)}
        .rfbtn.spin .ic,.rfbtn.bg .ic{animation:rfspin .8s linear infinite}
        .rfbtn.bg:not(.spin) .ic{opacity:.55}
        @keyframes rfspin{to{transform:rotate(360deg)}}

        /* ===== Modals, order detail, sheet connections ===== */
        .toast{z-index:80}
        .modal{position:fixed;inset:0;z-index:60;background:rgba(6,10,20,.62);backdrop-filter:blur(3px);display:flex;align-items:center;justify-content:center;padding:16px}
        .sheetbox{width:100%;max-width:580px;max-height:92vh;overflow:auto;background:var(--surface);border:1px solid var(--line);border-radius:24px;padding:22px;box-shadow:0 30px 80px -20px rgba(0,0,0,.55);animation:up .22s ease both}
        @media(max-width:600px){.modal{align-items:flex-end;padding:0}.sheetbox{border-radius:26px 26px 0 0;max-height:94vh;padding:20px 18px calc(22px + env(safe-area-inset-bottom))}}
        .mhead{display:flex;align-items:flex-start;gap:10px;margin-bottom:14px}
        .mhead>div{flex:1;min-width:0}
        .mhead h3{font-size:19px;font-weight:800;letter-spacing:-.01em;word-break:break-word}
        .mhead .tag{flex:none;margin-top:4px}
        .mhead .icbtn{flex:none;width:38px;height:38px}
        .sheetbox .sub{color:var(--muted);font-size:13.5px;line-height:1.5}
        .mh2{font-size:15px;font-weight:700;margin:22px 0 10px}
        .kv{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:8px;margin-bottom:14px}
        .kv>div{background:var(--bg);border:1px solid var(--line);border-radius:12px;padding:9px 12px;min-width:0}
        .kv span{display:block;font-size:11.5px;color:var(--muted);font-weight:600}
        .kv b{font-size:14.5px;word-break:break-word}
        .found .kv>div{background:var(--surface)}
        .tag.ok{background:var(--ok-soft);color:var(--ok)}
        .fhead{display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-bottom:12px}
        .fhead code{font-family:ui-monospace,Consolas,monospace;font-size:13.5px;color:var(--muted);word-break:break-all}
        .facts{display:flex;gap:8px;flex-wrap:wrap}
        .od-list{max-height:42vh}
        mark{background:#FDE68A;color:#1F2937;border-radius:4px;padding:1px 5px;font-weight:700}
        .clk{cursor:pointer}
        .h-item.conn.act{border-color:var(--ok)}
        .cmsg{font-size:13.5px;font-weight:600;margin:2px 0 10px;min-height:20px;color:var(--muted)}
        .cmsg.ok{color:var(--ok)}.cmsg.bad{color:var(--bad)}
        .linkbtn{display:flex;align-items:center;justify-content:center;gap:8px;width:100%;margin-top:14px;padding:10px;background:none;border:0;color:var(--muted);font-weight:600;font-size:13.5px;cursor:pointer;border-radius:12px}
        .linkbtn:hover{color:var(--brand)}
        .linkbtn b{color:var(--brand)}

        /* ===== Categories ===== */
        .cpill{border:1.5px solid var(--line);background:var(--bg);color:var(--ink);border-radius:99px;padding:8px 14px;font-weight:700;font-size:13.5px;cursor:pointer;display:inline-flex;gap:7px;align-items:center}
        .cpill small{font-weight:600;color:var(--muted);font-size:12.5px}
        .cpill.on{border-color:var(--brand);background:var(--brand-soft);color:var(--brand)}
        .cpill.on small{color:var(--brand)}
        .pills{display:flex;gap:8px;flex-wrap:wrap;margin:0 0 14px}
        .selinfo{font-size:13.5px;font-weight:600;color:var(--muted);margin:-2px 0 14px}
        .cgrid{width:100%;border-collapse:collapse;font-size:13.5px}
        .cgrid th,.cgrid td{padding:9px 6px;text-align:center;border-bottom:1px solid var(--line)}
        .cgrid th:first-child,.cgrid td:first-child{text-align:left;font-weight:700}
        .cgrid th{color:var(--muted);font-weight:600;font-size:12.5px}
        .cgrid td.z{color:var(--muted)}

        /* ===== Dropdowns (dark + light) ===== */
        :root{color-scheme:light}
        @media(prefers-color-scheme:dark){:root{color-scheme:dark}}
        select{font:inherit;color:var(--ink);-webkit-appearance:none;appearance:none;cursor:pointer;padding-right:44px;text-overflow:ellipsis;
          background-image:url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='18' height='18' viewBox='0 0 24 24' fill='none' stroke='%238C98B2' stroke-width='2.4' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpath d='m6 9 6 6 6-6'/%3E%3C/svg%3E");
          background-repeat:no-repeat;background-position:right 14px center;background-size:18px}
        select:focus{outline:none;border-color:var(--brand);background-color:var(--surface)}
        option{background:var(--surface);color:var(--ink);padding:8px}
        .row2{display:grid;grid-template-columns:1fr 1fr;gap:12px}
        .selinfo{font-size:13.5px;font-weight:600;color:var(--muted);margin:-2px 0 14px}

        /* ===== Settings ===== */
        .setcard{padding:0;overflow:hidden}
        .sethead{display:flex;gap:14px;align-items:flex-start;padding:22px 22px 0}
        .seticon{width:46px;height:46px;border-radius:14px;display:grid;place-items:center;flex:none;background:linear-gradient(135deg,#4F6BFF,#2447F5);color:#fff;box-shadow:0 10px 22px -10px rgba(36,71,245,.7)}
        .seticon.sh{background:linear-gradient(135deg,#19B98A,#0E9F6E);box-shadow:0 10px 22px -10px rgba(14,159,110,.7)}
        .sethead h3{font-size:18px}
        .sethead .sub{margin:2px 0 0}
        .setbody{padding:18px 22px 22px}
        .connbox{display:flex;align-items:center;gap:12px;padding:14px 16px;border:1px solid var(--line);border-radius:14px;background:var(--bg);margin-bottom:14px}
        .connbox .dot{width:10px;height:10px;border-radius:50%;background:var(--ok);box-shadow:0 0 0 4px var(--ok-soft);flex:none}
        .cmeta{flex:1;min-width:0}
        .cmeta b{display:block;font-size:15.5px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
        .cmeta span{display:block;color:var(--muted);font-size:12.5px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
        .pinrow{display:grid;gap:0}
        .hint{display:flex;gap:8px;align-items:center;color:var(--muted);font-size:12.5px;margin:-4px 0 14px}
        .hint .ic{width:16px;height:16px}
        .pinrow input{letter-spacing:.2em}
        .pinrow input::placeholder{letter-spacing:0}
        @media(max-width:600px){.sethead{padding:18px 16px 0}.setbody{padding:16px}}

        /* ===== Success popup ===== */
        .modal.center{align-items:center;padding:18px}
        .modal.center .sheetbox{max-width:380px;border-radius:26px;text-align:center;padding:30px 24px 24px}
        .okring{width:78px;height:78px;border-radius:50%;margin:0 auto 18px;display:grid;place-items:center;background:var(--ok-soft);color:var(--ok);box-shadow:0 0 0 10px color-mix(in srgb,var(--ok-soft) 55%,transparent);animation:pop .45s cubic-bezier(.2,1.4,.4,1) both}
        .okring .ic{width:38px;height:38px;stroke-width:2.4}
        @keyframes pop{from{transform:scale(.3);opacity:0}to{transform:scale(1);opacity:1}}
        .okbox h3{font-size:21px;font-weight:800;margin-bottom:6px}
        .okbox .sub{margin:0 0 22px}

        /* ===== Small fixes ===== */
        .pinrow .field{margin-bottom:14px}
        .top>div{min-width:0}
        .top h1{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
        @media(max-width:600px){.top{gap:8px}.top p{display:none}.top h1{font-size:17px;white-space:normal;line-height:1.15}.top .pill{font-size:11.5px;padding:6px 10px}}
        /* ===== Add Stock (compact) ===== */
        .ahead{display:flex;justify-content:space-between;align-items:flex-start;gap:10px;margin-bottom:12px}
        .cbadge{font-size:12px;font-weight:700;padding:5px 11px;border-radius:99px;background:var(--brand-soft);color:var(--brand);white-space:nowrap}
        .arow{display:grid;grid-template-columns:78px minmax(0,1fr);gap:10px;align-items:center;margin-bottom:10px}
        .arow>label{margin:0}
        .sg{display:flex;gap:3px;background:var(--bg);border:1px solid var(--line);border-radius:12px;padding:3px}
        .sg button{flex:1;border:0;background:transparent;color:var(--muted);font-weight:700;font-size:12.5px;padding:8px 6px;border-radius:9px;cursor:pointer;white-space:nowrap;transition:background .15s,color .15s}
        .sg button.on{background:var(--surface);color:var(--brand);box-shadow:var(--sh)}
        .lbrow{display:flex;justify-content:space-between;align-items:center;margin:4px 0 6px}
        .lbrow label{margin:0}
        .tools{display:flex;gap:6px}
        .mini{border:1px solid var(--line);background:var(--bg);color:var(--ink);border-radius:9px;padding:4px 10px;font-size:12px;font-weight:700;cursor:pointer;display:inline-flex;gap:5px;align-items:center}
        .mini:hover{border-color:var(--brand);color:var(--brand)}
        .mini .ic{width:14px;height:14px}
        #addTxt{min-height:120px}
        .achips{display:flex;gap:6px;flex-wrap:wrap;margin:10px 0 2px;min-height:26px}
        .ac{font-size:12px;font-weight:700;padding:4px 10px;border-radius:99px;background:var(--bg);border:1px solid var(--line);color:var(--muted)}
        .ac.ok{background:var(--ok-soft);color:var(--ok);border-color:transparent}
        .ac.warn{background:var(--warn-soft);color:var(--warn);border-color:transparent}
        .chk{display:flex;gap:8px;align-items:center;text-transform:none;letter-spacing:0;font-size:12.5px;font-weight:600;color:var(--muted);margin:8px 0 12px}
        .chk input{width:auto}
        @media(max-width:480px){.arow{grid-template-columns:1fr;gap:5px}.sg button{font-size:12px;padding:8px 4px}}
        .pwbar{background:var(--surface);border:1px solid var(--warn);border-radius:var(--r-sm);padding:10px 12px;margin-bottom:10px}
        .pwfix{display:flex;gap:8px}.pwfix input{padding:8px 12px;font-size:14px}.pwfix .btn{flex:none}
        .pwp{margin:0 0 10px}
        .pwrow{display:flex;align-items:center;gap:8px;flex-wrap:wrap;background:var(--surface);border:1px solid var(--line);border-radius:var(--r-sm);padding:7px 10px;margin-bottom:6px;font-size:13px}
        .pwrow code{font-family:ui-monospace,Consolas,monospace;font-weight:700;background:var(--bg);padding:2px 8px;border-radius:7px;word-break:break-all}
        .pwrow span{color:var(--muted);font-weight:600}
        .pwrow .sp{flex:1}
        .verwarn{background:var(--warn-soft);color:var(--warn);border:1px solid var(--warn);border-radius:var(--r-sm);padding:10px 14px;font-size:13px;line-height:1.5}
        /* ===== Themed scrollbars (app theme colour, every scroll area) ===== */
        *{scrollbar-width:thin;scrollbar-color:var(--brand) color-mix(in srgb,var(--brand) 12%,transparent)}
        ::-webkit-scrollbar{width:8px;height:8px}
        ::-webkit-scrollbar-track{background:color-mix(in srgb,var(--brand) 10%,transparent);border-radius:99px}
        ::-webkit-scrollbar-thumb{background:linear-gradient(180deg,var(--brand),var(--brand-d));border-radius:99px;border:1.5px solid transparent;background-clip:padding-box}
        ::-webkit-scrollbar-thumb:hover,::-webkit-scrollbar-thumb:active{background:var(--brand-d);background-clip:padding-box}
        ::-webkit-scrollbar-corner{background:transparent}
        .uids::-webkit-scrollbar,textarea::-webkit-scrollbar,.namedd::-webkit-scrollbar{width:7px;height:7px}
        /* ===== Progress bar ===== */
        #loader{position:fixed;top:0;left:0;right:0;height:3px;z-index:120;opacity:0;pointer-events:none;transition:opacity .2s;overflow:hidden;background:color-mix(in srgb,var(--brand) 14%,transparent)}
        #loader.on{opacity:1}
        #loader i{display:block;height:100%;width:38%;border-radius:99px;background:linear-gradient(90deg,transparent,var(--brand),#8AA2FF,transparent);animation:ldbar 1.05s ease-in-out infinite}
        @keyframes ldbar{from{transform:translateX(-110%)}to{transform:translateX(280%)}}
        @media(prefers-reduced-motion:reduce){#loader i{animation:none;width:100%}}
        .okring.sm{width:44px;height:44px;margin:0;flex:none;box-shadow:0 0 0 5px color-mix(in srgb,var(--ok-soft) 55%,transparent)}
        .okring.sm .ic{width:22px;height:22px}
        .skel{height:54px;border-radius:var(--r-sm);background:linear-gradient(90deg,var(--bg),color-mix(in srgb,var(--line) 70%,var(--bg)),var(--bg));background-size:200% 100%;animation:skl 1.2s linear infinite}
        @keyframes skl{to{background-position:-200% 0}}

        /* ===== FB IDs Vault polish ===== */
        html{overscroll-behavior-y:contain;-webkit-text-size-adjust:100%}
        body{-webkit-touch-callout:none}
        button,.nav,.chip,.seg,.sg,.brand,.pill,.sl,label{-webkit-user-select:none;user-select:none}
        input,textarea,.uids,code,.h-item,.found{-webkit-user-select:text;user-select:text}
        ::selection{background:color-mix(in srgb,var(--brand) 30%,transparent)}
        .hero b,.sc b,.kpi b,.tot,.qty,.cbadge,#sbAv,.pill{font-variant-numeric:tabular-nums}
        button{touch-action:manipulation}
        .btn,.chip,.mini,.icbtn,.rfbtn,.nav button,.seg button,.sg button{transition:transform .12s ease,background .15s,box-shadow .15s,border-color .15s,color .15s}
        .btn:active,.icbtn:active,.rfbtn:active,.mini:active,.seg button:active{transform:scale(.97)}
        .btn:disabled{opacity:.55;filter:saturate(.7);cursor:not-allowed;box-shadow:none}
        :is(button,select,input,textarea,a):focus-visible{outline:2px solid var(--brand);outline-offset:2px}
        input:focus-visible,textarea:focus-visible,select:focus-visible{outline:none}
        .logo{background:linear-gradient(145deg,#4D6DFF,#2036C9);box-shadow:0 8px 18px -8px rgba(47,84,245,.9),inset 0 1px 0 rgba(255,255,255,.25)}
        .logo .ic{stroke-width:1.7}
        .card{transition:border-color .2s,box-shadow .2s}
        .h-item:active{transform:scale(.995)}
        .toast{border-radius:14px;backdrop-filter:blur(10px)}
        textarea{resize:vertical;line-height:1.55}
        .modal .sheetbox{overscroll-behavior:contain}
        /* settings rows (Security) */
        .swlist{display:grid;gap:4px;padding-top:12px}
        .swrow{display:flex;align-items:center;justify-content:space-between;gap:16px;padding:14px 0;border-bottom:1px solid var(--line)}
        .swrow:last-child{border-bottom:0;padding-bottom:0}
        .swrow>div:first-child{min-width:0}
        .swrow b{display:block;font-size:15px;font-weight:700;color:var(--ink)}
        .swrow small{display:block;margin-top:2px;font-size:12.5px;line-height:1.4;color:var(--muted)}
        .swrow select{width:auto;min-width:132px;flex:none;padding-top:10px;padding-bottom:10px}
        .tgl{position:relative;flex:none;width:50px;height:30px;display:block;cursor:pointer}
        .tgl input{position:absolute;inset:0;width:100%;height:100%;opacity:0;margin:0;padding:0;cursor:pointer;z-index:1}
        .tgl i{position:absolute;inset:0;border-radius:99px;background:color-mix(in srgb,var(--muted) 35%,transparent);transition:background .2s}
        .tgl i::after{content:"";position:absolute;left:3px;top:3px;width:24px;height:24px;border-radius:50%;background:#fff;box-shadow:0 2px 6px rgba(0,0,0,.28);transition:transform .2s cubic-bezier(.3,.8,.3,1)}
        .tgl input:checked+i{background:linear-gradient(135deg,#4767FF,#2442D9)}
        .tgl input:checked+i::after{transform:translateX(20px)}
        .tgl input:focus-visible+i{outline:2px solid var(--brand);outline-offset:2px}
        .setbody .row2 .btn{white-space:nowrap;padding-left:12px;padding-right:12px}
        .swrow:has(+ .swrow.hidden){border-bottom:0;padding-bottom:0}
        @media(max-width:480px){.swrow{align-items:flex-start;flex-wrap:wrap}.swrow select{width:100%}.swrow .tgl{margin-top:2px}.swlist .swrow:has(.tgl){flex-wrap:nowrap}}
        .updbar{display:flex;align-items:center;gap:12px;flex-wrap:wrap;background:var(--brand-soft);color:var(--brand);border-color:color-mix(in srgb,var(--brand) 40%,transparent)}
        .updbar .t{flex:1;min-width:180px;line-height:1.45}
        .updbar .btn{width:auto;padding:9px 18px;border-radius:11px;font-size:13px;white-space:nowrap}
        .updbar .x{background:transparent;border:0;color:inherit;font-weight:700;cursor:pointer;padding:8px 6px}
        .hidden{display:none!important}

        /* ===== PRO DASHBOARD v3 ===== */
        :root{--bg:#F3F6FC;--surface:#fff;--surface2:#F6F8FD;--ink:#0B1324;--muted:#64708C;--line:#E4E9F4;--brand:#3B5BFF;--brand-d:#2B45D6;--brand-soft:#E9EEFF;--ac:linear-gradient(135deg,#4F6BFF,#7A5BFF);--r:18px;--r-sm:12px;--sh:0 1px 2px rgba(15,23,42,.04),0 12px 32px -18px rgba(15,23,42,.18)}
        @media(prefers-color-scheme:dark){:root{--bg:#070B14;--surface:#0D1424;--surface2:#111A2E;--ink:#EAF0FF;--muted:#8A97B5;--line:#1A2540;--brand:#6482FF;--brand-d:#8AA0FF;--brand-soft:#15204A;--sh:0 1px 0 rgba(255,255,255,.04) inset,0 16px 36px -20px rgba(0,0,0,.8)}}
        html,body{background:var(--bg)}
        body{background:radial-gradient(900px 420px at 90% -8%,color-mix(in srgb,var(--brand) 15%,transparent),transparent 60%),var(--bg);background-attachment:fixed}
        .side,.shell .side{background:var(--surface);border-right:1px solid var(--line);color:var(--muted);box-shadow:none}
        .brand{color:var(--ink)}
        .nav button{color:var(--muted)}.nav button:hover{color:var(--ink);background:var(--surface2)}
        .nav button.on{background:var(--brand-soft);color:var(--brand);box-shadow:inset 3px 0 0 var(--brand)}
        .sfoot{background:var(--surface2);border:1px solid var(--line);color:var(--muted)}.sfoot b{color:var(--ink)}.sfoot .meter{background:var(--line)}
        .side .logout.rep{background:var(--surface2);color:var(--ink);border:1px solid var(--line)}
        .side .logout.rep:hover{border-color:var(--brand);color:var(--brand)}
        @media(max-width:860px){.shell .side{border-radius:0 24px 24px 0;box-shadow:24px 0 60px -24px rgba(0,0,0,.6)}}
        .top{background:color-mix(in srgb,var(--bg) 78%,transparent);border-bottom:1px solid var(--line)}
        .sync{font-size:11.5px;font-weight:600;color:var(--muted);white-space:nowrap}
        @media(max-width:700px){.sync{display:none}}
        .card,.kpi,.sc{background:var(--surface);border:1px solid var(--line);box-shadow:var(--sh)}
        .card>h3:first-child::before{content:"";display:inline-block;width:4px;height:14px;border-radius:4px;background:var(--ac);margin-right:9px;vertical-align:-1px}
        input,textarea{background:var(--surface2)}
        /* gauge hero */
        .hero{grid-template-columns:auto 1fr auto;align-items:center;background:linear-gradient(135deg,#4561FF,#6A4DF0 120%)}
        .hero.low{background:linear-gradient(135deg,#F2711C,#C2410C)}
        .gauge{--pc:0;position:relative;width:62px;height:62px;border-radius:50%;display:grid;place-items:center;background:conic-gradient(#fff calc(var(--pc)*1%),rgba(255,255,255,.22) 0)}
        .gauge::before{content:"";position:absolute;inset:6px;border-radius:50%;background:#4B56F0}
        .hero.low .gauge::before{background:#D9560F}
        .hero .gauge b{position:relative;font-size:13.5px;letter-spacing:0}
        .hbar{grid-column:1/-1}
        /* option chips (replace dropdowns) */
        .opts{display:flex;flex-wrap:wrap;gap:8px}
        .opt{flex:1 1 auto;min-width:78px;display:inline-flex;align-items:center;justify-content:center;gap:8px;padding:10px 14px;border-radius:12px;border:1.5px solid var(--line);background:var(--surface2);color:var(--ink);font-weight:700;font-size:13.5px;cursor:pointer}
        .opt small{font-size:11.5px;font-weight:700;padding:2px 8px;border-radius:99px;background:var(--line);color:var(--muted);font-variant-numeric:tabular-nums}
        .opt:hover{border-color:var(--brand)}
        .opt.on{background:var(--ac);border-color:transparent;color:#fff;box-shadow:0 10px 22px -12px var(--brand)}
        .opt.on small{background:rgba(255,255,255,.24);color:#fff}
        .opt.low:not(.on) small{background:#FDE7D3;color:#B45309}
        .opt.zero:not(.on){opacity:.5}.opt:active{transform:scale(.97)}
        .chip{background:var(--surface2)}.chip.on{background:var(--ac);color:#fff;border-color:transparent}
        .sumline{min-height:18px;font-size:13px;font-weight:600;color:var(--muted);margin:-6px 0 12px}.sumline.bad{color:var(--bad)}
        .btn{background:var(--ac);box-shadow:0 12px 24px -12px var(--brand)}.btn:hover{background:var(--ac);filter:brightness(1.08)}
        .btn.ghost{background:var(--brand-soft);box-shadow:none}.btn.ghost:hover{background:var(--brand-soft);filter:brightness(.96)}
        .btn:disabled::before{content:"";width:14px;height:14px;border-radius:50%;border:2px solid rgba(255,255,255,.4);border-top-color:#fff;animation:rfspin .7s linear infinite}
        .btn.ghost:disabled::before{border-color:color-mix(in srgb,var(--brand) 30%,transparent);border-top-color:var(--brand)}
        .meter{height:10px;background:var(--surface2);border:1px solid var(--line)}
        .meter i{background:linear-gradient(90deg,#14B88A,#35D9AE)}.meter.low i{background:linear-gradient(90deg,#F97316,#FDBA74)}
        .bar i{background:color-mix(in srgb,var(--brand) 38%,transparent)}.bar:last-child i{background:var(--ac)}
        .sg button.on{background:var(--ac);color:#fff;box-shadow:none}
        .swrow .sg{flex:none}@media(max-width:480px){.swrow .sg{width:100%}}
        /* new loading indicator: floating capsule with ring */
        #loader{position:fixed;top:12px;left:50%;right:auto;height:auto;display:flex;align-items:center;gap:10px;padding:8px 16px 8px 10px;border-radius:99px;overflow:visible;background:color-mix(in srgb,var(--surface) 86%,transparent);border:1px solid var(--line);box-shadow:0 14px 34px -14px rgba(0,0,0,.55);backdrop-filter:blur(14px);transform:translate(-50%,-18px) scale(.96);transition:opacity .2s,transform .25s}
        #loader.on{transform:translate(-50%,0)}
        #loader .ring{width:20px;height:20px;border-radius:50%;background:conic-gradient(transparent 0,var(--brand) 80%,#A08BFF);-webkit-mask:radial-gradient(farthest-side,transparent calc(100% - 3px),#000 calc(100% - 2px));mask:radial-gradient(farthest-side,transparent calc(100% - 3px),#000 calc(100% - 2px));animation:rfspin .8s linear infinite}
        #loader b{font-size:12.5px;font-weight:700;color:var(--ink);white-space:nowrap}
        /* update download bar */
        .pbar{height:10px;border-radius:99px;background:color-mix(in srgb,var(--brand) 18%,transparent);overflow:hidden;margin-top:8px}
        .pbar i{display:block;height:100%;width:0;border-radius:99px;background:linear-gradient(90deg,#4F6BFF,#9B7BFF,#4F6BFF);background-size:200% 100%;animation:pbs 1.2s linear infinite;box-shadow:0 0 14px color-mix(in srgb,var(--brand) 70%,transparent);transition:width .4s}
        @keyframes pbs{to{background-position:-200% 0}}
        .pct{font-weight:800;font-variant-numeric:tabular-nums}
        body{background-attachment:scroll}
        /* popups: sheets, dialogs, toasts */
        .modal,.dlg{background:rgba(4,8,18,.66);backdrop-filter:blur(4px)}
        .sheetbox{border-radius:26px;box-shadow:0 30px 80px -24px rgba(0,0,0,.75)}
        .modal:not(.hidden) .sheetbox{animation:popIn .26s cubic-bezier(.2,.8,.2,1)}
        @keyframes popIn{from{opacity:0;transform:translateY(18px) scale(.97)}to{opacity:1;transform:none}}
        @media(max-width:600px){.modal:not(.center) .sheetbox::before{content:"";display:block;width:42px;height:4px;border-radius:4px;background:var(--line);margin:-6px auto 14px}.modal:not(.hidden) .sheetbox{animation-name:sheetUp}@keyframes sheetUp{from{transform:translateY(40px);opacity:.4}to{transform:none;opacity:1}}}
        .mhead h3{letter-spacing:-.02em}.mhead .icbtn{border-radius:12px;background:var(--surface2);border:1px solid var(--line)}
        .okring{background:linear-gradient(135deg,color-mix(in srgb,var(--ok) 22%,transparent),color-mix(in srgb,var(--ok) 8%,transparent))}
        .dlg{position:fixed;inset:0;z-index:95;display:flex;align-items:center;justify-content:center;padding:18px}
        .dlg.hidden{display:none}
        .dbox{width:100%;max-width:360px;background:var(--surface);border:1px solid var(--line);border-radius:26px;padding:26px 22px 20px;text-align:center;box-shadow:0 30px 80px -24px rgba(0,0,0,.8);animation:popIn .24s cubic-bezier(.2,.8,.2,1)}
        .dic{width:58px;height:58px;margin:0 auto 14px;border-radius:50%;display:grid;place-items:center;font-size:28px;font-weight:800;background:var(--brand-soft);color:var(--brand);box-shadow:0 0 0 8px color-mix(in srgb,var(--brand) 9%,transparent)}
        .dic.bad{background:#FFE9EC;color:#E0334F;box-shadow:0 0 0 8px rgba(224,51,79,.09)}
        @media(prefers-color-scheme:dark){.dic.bad{background:#3A1520;color:#FF6B84}}
        .dbox h3{font-size:19px;font-weight:800;letter-spacing:-.02em;margin-bottom:6px}
        .dbox p{color:var(--muted);font-size:14px;line-height:1.55;margin-bottom:20px;word-break:break-word}
        .drow{display:grid;grid-template-columns:1fr 1fr;gap:10px}
        .btn.dng{background:linear-gradient(135deg,#F0506E,#D6336C);box-shadow:0 12px 24px -12px #E0334F}
        .toast{background:var(--surface);color:var(--ink);border:1px solid var(--line);border-left:4px solid var(--brand);border-radius:14px;padding:12px 18px;backdrop-filter:none;max-width:min(92vw,420px);text-align:left;box-shadow:0 18px 40px -16px rgba(0,0,0,.6);z-index:120}
        .btn.loading{position:relative;overflow:hidden;pointer-events:none;opacity:1}
        .btn.loading::before{display:none}
        .btn.loading::after{content:"";position:absolute;left:0;bottom:0;height:4px;width:100%;background:rgba(255,255,255,.92);transform-origin:left;animation:bgrow 7s cubic-bezier(.1,.7,.2,1) forwards}
        .btn.loading .bspin{width:16px;height:16px;border-radius:50%;border:2.5px solid rgba(255,255,255,.35);border-top-color:#fff;animation:rfspin .7s linear infinite}
        .btn.loading{background:linear-gradient(110deg,#4F6BFF 30%,#8C74FF 50%,#4F6BFF 70%);background-size:220% 100%;animation:bshine 1.4s linear infinite}
        @keyframes bgrow{from{transform:scaleX(.04)}to{transform:scaleX(.94)}}
        @keyframes bshine{to{background-position:-220% 0}}
        .top{backdrop-filter:none;-webkit-backdrop-filter:none;background:color-mix(in srgb,var(--bg) 94%,transparent)}
        #updPanel{margin:0 0 14px}
        @media(prefers-reduced-motion:reduce){#loader .ring,.pbar i{animation-duration:3s}}

        /* ===== Long name fix: never let text widen the page ===== */
        html,body{max-width:100%;overflow-x:hidden}
        body *{min-width:0}
        .h-item .who,.cmeta,.mhead>div,.kv>div,.card,.field,.sub,#resTitle,.dbox p{min-width:0;max-width:100%}
        .h-item .who b,.h-item .who span,.sub,#resTitle,#odTitle,#odSub,.kv b,.kv span,.mhead h3,.fhead,.pwrow,.empty{overflow-wrap:anywhere;word-break:break-word;white-space:normal}
        .h-item .who{min-width:0;flex:1 1 120px}
        .cmeta b,.cmeta span{max-width:100%}
        input,select,textarea{max-width:100%;min-width:0}

        /* ===== Custom name suggestions (themed) ===== */
        .ddwrap{position:relative}
        .namedd{position:absolute;left:0;right:0;top:calc(100% + 6px);z-index:40;max-height:224px;overflow-y:auto;overscroll-behavior:contain;background:var(--surface);border:1px solid var(--line);border-radius:var(--r-sm);padding:6px;box-shadow:0 18px 40px -16px rgba(0,0,0,.45);}
        .namedd.hidden{display:none}
        .namedd::-webkit-scrollbar{width:8px}
        .namedd::-webkit-scrollbar-track{background:transparent;margin:6px 0}
                .ddi{display:block;width:100%;text-align:left;border:0;background:transparent;color:var(--ink);font:inherit;font-weight:600;font-size:14px;padding:10px 12px;border-radius:9px;cursor:pointer;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
        .ddi:hover,.ddi:active,.ddi:focus{background:var(--brand-soft);color:var(--brand);outline:0}

        /* ===== Settings overview ===== */
        .setsum{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:10px}
        .setsum>div{background:var(--surface);border:1px solid var(--line);border-radius:14px;padding:11px 14px;box-shadow:var(--sh);min-width:0}
        .setsum span{display:block;font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.06em;color:var(--muted)}
        .setsum b{display:block;font-size:15.5px;font-weight:800;margin-top:2px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
        .setsum b.ok{color:var(--ok)}.setsum b.warn{color:var(--warn)}
        .setsec{font-size:11.5px;font-weight:800;text-transform:uppercase;letter-spacing:.09em;color:var(--muted);margin:10px 4px -8px}
        .tgl input:disabled{cursor:not-allowed}
        .tgl:has(input:disabled){opacity:.55}

        /* ===== Compact Sell / Add Stock (tap options) ===== */
        .cmp .field{margin-bottom:9px}
        .cmp label{margin-bottom:4px;font-size:11px}
        .cmp .opts{gap:6px}
        .cmp .opt{flex:1 1 auto;min-width:0;padding:7px 10px;gap:6px;font-size:13px;border-radius:10px;border-width:1px}
        .cmp .opt small{font-size:11px;padding:1px 7px}
        .cmp .opt.on{box-shadow:0 6px 14px -10px var(--brand)}
        .fpair{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:0 12px}
        .opts.sm{gap:6px}.opts.sm .opt{flex:0 1 auto;min-width:0;padding:7px 14px;font-size:13px;border-radius:10px}
        @media(max-width:519px){
          .row3{grid-template-columns:1fr 1fr;gap:0 10px}
          .row3>.field:first-child{grid-column:1/-1}
          .seg button{padding:8px 11px}
          .seg small{font-size:10.5px}
          .selinfo{margin:-2px 0 10px}
        }

        /* ===== Add Stock helpers ===== */
        .fmtbox{margin-top:8px;font-size:12.5px;color:var(--muted);line-height:1.5}
        .fmtbox b{color:var(--ink);font-family:ui-monospace,Consolas,monospace}
        .pvbox{margin:8px 0 2px;font-size:12.5px;color:var(--muted);background:var(--bg);border:1px dashed var(--line);border-radius:10px;padding:8px 11px;line-height:1.6;word-break:break-all}
        .pvbox code{font-family:ui-monospace,Consolas,monospace;color:var(--ink);font-weight:700}
        .pvbox b{color:var(--ok)}.pvbox b.no{color:var(--warn)}.pvbox i{font-style:normal;opacity:.8}

        /* ===== Login (new layout) ===== */
        #login{position:relative;overflow:hidden;padding:22px;background:var(--bg)}
        .lg-bg{position:absolute;inset:-20%;background:radial-gradient(520px 360px at 15% 10%,color-mix(in srgb,var(--brand) 34%,transparent),transparent 70%),radial-gradient(480px 340px at 90% 90%,color-mix(in srgb,#8B5CF6 30%,transparent),transparent 70%);filter:blur(10px);animation:lgdrift 14s ease-in-out infinite alternate;pointer-events:none}
        @keyframes lgdrift{from{transform:translate3d(-2%,-1%,0)}to{transform:translate3d(2%,2%,0)}}
        .login-card.lg2{position:relative;max-width:390px;padding:34px 26px 22px;text-align:center;border-radius:30px;background:color-mix(in srgb,var(--surface) 86%,transparent);backdrop-filter:blur(18px) saturate(1.3);border:1px solid color-mix(in srgb,var(--line) 80%,transparent);box-shadow:0 40px 80px -36px rgba(8,12,30,.7)}
        .lg-badge{width:84px;height:84px;margin:0 auto 18px;border-radius:50%;display:grid;place-items:center;background:radial-gradient(circle,color-mix(in srgb,var(--brand) 26%,transparent),transparent 70%);position:relative}
        .lg-badge::after{content:"";position:absolute;inset:6px;border-radius:50%;border:1px solid color-mix(in srgb,var(--brand) 40%,transparent);animation:lgpulse 2.6s ease-out infinite}
        @keyframes lgpulse{from{transform:scale(.86);opacity:.9}to{transform:scale(1.25);opacity:0}}
        .lg-badge .logo{width:58px;height:58px;border-radius:18px;margin:0;box-shadow:0 16px 30px -10px rgba(47,84,245,.85)}
        .lg-badge .logo .ic{width:28px;height:28px}
        .login-card.lg2 h1{font-size:27px;margin:0}
        .login-card.lg2 p{margin:6px 0 20px;font-size:14px}
        .lgpin{text-align:left}
        .lgpin label{text-align:left;margin-bottom:7px}
        .lgpin input{height:56px;font-size:22px;letter-spacing:.42em;text-align:center;padding-left:48px;padding-right:48px;border-radius:16px;font-weight:700}
        .lgpin input::placeholder{letter-spacing:.3em;font-weight:400;opacity:.5}
        .lgrow{display:grid;gap:10px;margin-top:14px}
        .lgrow .btn{height:52px;border-radius:16px;font-size:15.5px}
        .login-card.lg2 .err{min-height:20px;margin:8px 0 0}
        .lg-sheet{display:flex;align-items:center;gap:9px;width:100%;margin-top:10px;padding:11px 13px;border-radius:14px;background:var(--bg);border:1px solid var(--line);color:var(--muted);font-size:13px;cursor:pointer;text-align:left}
        .lg-sheet:hover{border-color:var(--brand)}
        .lg-sheet .ic{width:18px;height:18px;color:var(--brand)}
        .lg-sheet span{flex:1;min-width:0}
        .lg-sheet b{color:var(--ink);display:block;font-size:13.5px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
        .lg-sheet em{font-style:normal;font-weight:700;color:var(--brand);font-size:12.5px}
        .lg-foot{margin-top:14px;font-size:11.5px;color:var(--muted);opacity:.8;display:flex;gap:6px;justify-content:center;align-items:center}
        .lg-foot .ic{width:13px;height:13px}
        @media(prefers-reduced-motion:reduce){.lg-bg,.lg-badge::after{animation:none}}

        /* ===== DP separate ===== */
        .dpbig .opts{gap:8px}
        .dpbig .opt{flex:1 1 0;padding:9px 8px;font-size:13.5px;font-weight:800;border-radius:12px}
        .dpbig .opt.on{background:linear-gradient(135deg,#19B98A,#0E9F6E);color:#fff;border-color:transparent;box-shadow:0 8px 18px -10px rgba(14,159,110,.9)}
        .dpbig .opt:first-child.on{background:linear-gradient(135deg,var(--brand),var(--brand-d))}
        .dpbig .opt:last-child.on{background:linear-gradient(135deg,#667085,#475467)}
        .cgh{display:flex;justify-content:space-between;align-items:center;font-size:12px;font-weight:800;text-transform:uppercase;letter-spacing:.06em;color:var(--muted);margin:12px 0 2px}
        .cgh:first-child{margin-top:0}
        .cgh span{font-size:13px;color:var(--ink)}
        .cgh.dp{color:var(--ok)}
        .tag.dpt{background:var(--ok-soft);color:var(--ok)}

        /* ===== Enhancements ===== */
        .rep{display:flex;align-items:center;justify-content:space-between;gap:10px;margin:-4px 0 12px;padding:8px 12px;border-radius:12px;background:var(--brand-soft);color:var(--brand);font-size:12.5px;font-weight:600}
        .rep b{font-weight:800}
        .rep .mini{background:var(--surface);flex:none}
        #ordQuick{margin:0 0 8px}
        #ordSum{margin:0 0 12px}
    </style>
    <style>#app.staff [data-t=orders],#app.staff [data-t=cust],#app.staff [data-t=add],#app.staff [data-t=ret],#app.staff [data-t=money],#app.staff [data-t=sec],#app.staff .sc,#app.staff .logout.rep,#app.staff #pinWarn{display:none!important}</style><style>.ckt{display:grid;grid-template-columns:repeat(2,1fr);gap:8px;margin:16px 0 10px}.ckt button{border:1.5px solid var(--line);background:var(--surface2);border-radius:14px;padding:10px 6px;text-align:center;cursor:pointer;color:var(--ink)}.ckt b{display:block;font-size:24px;font-weight:800;line-height:1.2;font-variant-numeric:tabular-nums}.ckt span{font-size:11.5px;font-weight:700;color:var(--muted);text-transform:uppercase;letter-spacing:.05em}.ckt button.on{border-color:var(--brand);box-shadow:0 0 0 3px color-mix(in srgb,var(--brand) 16%,transparent)}.ckt .l b{color:var(--ok)}.ckt .d b{color:var(--bad)}.ckt .u b{color:var(--warn)}.ckrow{display:flex;gap:10px;align-items:center;padding:4px 0;border-bottom:1px solid var(--line)}.ckrow:last-child{border-bottom:0}.ckdot{width:9px;height:9px;border-radius:50%;flex:none}.ckdot.live{background:var(--ok)}.ckdot.dead{background:var(--bad)}.ckdot.unknown{background:var(--warn)}.ckact{display:grid;gap:10px;margin-top:12px}.legend{margin-top:16px;border:1px solid var(--line);border-radius:14px;padding:12px 14px;background:var(--surface2);font-size:13px;line-height:1.65;color:var(--muted)}.legend>b:first-child{color:var(--ink)}.ckwarn{display:flex;align-items:center;gap:10px;flex-wrap:wrap;background:var(--warn-soft);color:var(--warn);border-radius:12px;padding:9px 12px;font-size:13px;font-weight:600;margin-bottom:10px}.ckwarn .btn{width:auto}.ckrow small{color:var(--muted);font-size:11.5px;text-align:right}</style></head>
<body>
<svg width="0" height="0" style="position:absolute" aria-hidden="true"><defs>
    <symbol id="i-vault" viewBox="0 0 24 24"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/><rect x="8" y="8.6" width="8" height="6" rx="1.3"/><path d="M10 11.6h.01M12.6 10.9h1.9M12.6 12.7h1.9"/></symbol>
    <symbol id="i-menu" viewBox="0 0 24 24"><path d="M4 7h16M4 12h16M4 17h16"/></symbol>
    <symbol id="i-logout" viewBox="0 0 24 24"><path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4M16 17l5-5-5-5M21 12H9"/></symbol>
    <symbol id="i-share" viewBox="0 0 24 24"><circle cx="18" cy="5" r="3"/><circle cx="6" cy="12" r="3"/><circle cx="18" cy="19" r="3"/><path d="M8.6 13.5l6.8 4M15.4 6.5l-6.8 4"/></symbol>
    <symbol id="i-cut" viewBox="0 0 24 24"><circle cx="6" cy="6" r="3"/><circle cx="6" cy="18" r="3"/><path d="M20 4L8.1 15.9M14.5 14.5L20 20M8.1 8.1L12 12"/></symbol>
    <symbol id="i-refresh" viewBox="0 0 24 24"><path d="M21 12a9 9 0 1 1-3-6.7"/><path d="M21 3v6h-6"/></symbol>
    <symbol id="i-lock" viewBox="0 0 24 24"><rect x="4" y="10" width="16" height="10" rx="2"/><path d="M8 10V7a4 4 0 0 1 8 0v3"/></symbol>
    <symbol id="i-sell" viewBox="0 0 24 24"><path d="M6 2 3 6v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2V6l-3-4z"/><path d="M3 6h18"/><path d="M16 10a4 4 0 0 1-8 0"/></symbol>
    <symbol id="i-orders" viewBox="0 0 24 24"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6M8 13h8M8 17h8"/></symbol>
    <symbol id="i-users" viewBox="0 0 24 24"><path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M23 21v-2a4 4 0 0 0-3-3.87M16 3.13a4 4 0 0 1 0 7.75"/></symbol>
    <symbol id="i-search" viewBox="0 0 24 24"><circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/></symbol>
    <symbol id="i-add" viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="18" rx="3"/><path d="M12 8v8M8 12h8"/></symbol>
    <symbol id="i-shield" viewBox="0 0 24 24"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/><path d="m9 12 2 2 4-4"/></symbol>
    <symbol id="i-eye" viewBox="0 0 24 24"><path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8S1 12 1 12z"/><circle cx="12" cy="12" r="3"/></symbol>
    <symbol id="i-eyeoff" viewBox="0 0 24 24"><path d="M17.94 17.94A10.07 10.07 0 0 1 12 20c-7 0-11-8-11-8a18.45 18.45 0 0 1 5.06-5.94M9.9 4.24A9.12 9.12 0 0 1 12 4c7 0 11 8 11 8a18.5 18.5 0 0 1-2.16 3.19m-6.72-1.07a3 3 0 1 1-4.24-4.24"/><path d="M1 1l22 22"/></symbol>
    <symbol id="i-box" viewBox="0 0 24 24"><path d="M21 8 12 3 3 8v8l9 5 9-5z"/><path d="m3 8 9 5 9-5M12 13v8"/></symbol>
    <symbol id="i-check" viewBox="0 0 24 24"><circle cx="12" cy="12" r="9"/><path d="m8 12 3 3 5-6"/></symbol>
    <symbol id="i-cal" viewBox="0 0 24 24"><rect x="3" y="4" width="18" height="18" rx="2"/><path d="M16 2v4M8 2v4M3 10h18"/></symbol>
    <symbol id="i-trend" viewBox="0 0 24 24"><path d="m3 17 6-6 4 4 8-8"/><path d="M14 7h7v7"/></symbol>
    <symbol id="i-coin" viewBox="0 0 24 24"><path d="M12 1v22"/><path d="M17 5H9.5a3.5 3.5 0 0 0 0 7h5a3.5 3.5 0 0 1 0 7H6"/></symbol>
    <symbol id="i-zap" viewBox="0 0 24 24"><path d="M13 2 3 14h9l-1 8 10-12h-9z"/></symbol>
    <symbol id="i-clock" viewBox="0 0 24 24"><circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/></symbol>
    <symbol id="i-copy" viewBox="0 0 24 24"><rect x="9" y="9" width="13" height="13" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></symbol>
    <symbol id="i-down" viewBox="0 0 24 24"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4M7 10l5 5 5-5M12 15V3"/></symbol>
    <symbol id="i-undo" viewBox="0 0 24 24"><path d="M3 7v6h6"/><path d="M21 17a9 9 0 0 0-15-6.7L3 13"/></symbol>
    <symbol id="i-swap" viewBox="0 0 24 24"><path d="M17 1l4 4-4 4"/><path d="M3 11V9a4 4 0 0 1 4-4h14M7 23l-4-4 4-4"/><path d="M21 13v2a4 4 0 0 1-4 4H3"/></symbol>
    <symbol id="i-filter" viewBox="0 0 24 24"><path d="M22 3H2l8 9.46V19l4 2v-8.54z"/></symbol>
    <symbol id="i-gear" viewBox="0 0 24 24"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 0 1 0 2.83 2 2 0 0 1-2.83 0l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 0 1-2 2 2 2 0 0 1-2-2v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 0 1-2.83 0 2 2 0 0 1 0-2.83l.06-.06a1.65 1.65 0 0 0 .33-1.82 1.65 1.65 0 0 0-1.51-1H3a2 2 0 0 1-2-2 2 2 0 0 1 2-2h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 0 1 0-2.83 2 2 0 0 1 2.83 0l.06.06a1.65 1.65 0 0 0 1.82.33H9a1.65 1.65 0 0 0 1-1.51V3a2 2 0 0 1 2-2 2 2 0 0 1 2 2v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 0 1 2.83 0 2 2 0 0 1 0 2.83l-.06.06a1.65 1.65 0 0 0-.33 1.82V9a1.65 1.65 0 0 0 1.51 1H21a2 2 0 0 1 2 2 2 2 0 0 1-2 2h-.09a1.65 1.65 0 0 0-1.51 1z"/></symbol>
    <symbol id="i-link" viewBox="0 0 24 24"><path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"/><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"/></symbol>
    <symbol id="i-x" viewBox="0 0 24 24"><path d="M18 6 6 18M6 6l12 12"/></symbol>
    <symbol id="i-trash" viewBox="0 0 24 24"><path d="M3 6h18M8 6V4h8v2M19 6l-1 14H6L5 6"/></symbol>
    <symbol id="i-sheet" viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="18" rx="2"/><path d="M3 9h18M3 15h18M9 3v18"/></symbol>
</defs></svg>

<!-- LOGIN -->
<section id="login">
    <div class="lg-bg" aria-hidden="true"></div>
    <form class="login-card lg2" onsubmit="return doLogin(event)">
        <div class="lg-badge"><div class="logo"><svg class="ic"><use href="#i-vault"/></svg></div></div>
        <h1>FB IDs Vault</h1>
        <p>Enter your PIN to unlock your stock.</p>
        <div class="field lgpin"><label for="pin">PIN</label>
            <div class="pw"><input id="pin" type="password" inputmode="numeric" autocomplete="current-password" placeholder="&bull;&bull;&bull;&bull;" required>
                <button type="button" class="eye" onclick="eye(this)" aria-label="Show or hide PIN"><svg class="ic"><use href="#i-eye"/></svg></button></div></div>
        <div class="lgrow">
            <button class="btn" id="loginBtn" type="submit">Unlock</button>
            <button class="btn ghost hidden" id="bioBtn" type="button" onclick="bioLogin()"><svg class="ic"><use href="#i-shield"/></svg>Unlock with fingerprint</button>
        </div>
        <div class="err" id="loginErr"></div>
        <button type="button" class="lg-sheet" onclick="openConn()"><svg class="ic"><use href="#i-sheet"/></svg><span>Google Sheet<b id="connLoginName">Main sheet</b></span><em>Change</em></button>
        <div class="lg-foot"><svg class="ic"><use href="#i-lock"/></svg>PIN protected &middot; works offline</div>
    </form>
</section>

<!-- APP -->
<div id="app" class="shell hidden">
    <div class="scrim" id="scrim" onclick="toggleMenu(false)"></div>
    <aside class="side">
        <div class="brand"><div class="logo"><svg class="ic"><use href="#i-vault"/></svg></div>FB IDs Vault</div>
        <nav class="nav" id="nav">
            <button data-t="sell" class="on" onclick="showTab('sell')"><svg class="ic"><use href="#i-sell"/></svg><span>Sell</span></button>
            <button data-t="orders" onclick="showTab('orders')"><svg class="ic"><use href="#i-orders"/></svg><span>Orders</span></button>
            <button data-t="cust" onclick="showTab('cust')"><svg class="ic"><use href="#i-users"/></svg><span>Customers</span></button>
            <button data-t="find" onclick="showTab('find')"><svg class="ic"><use href="#i-search"/></svg><span>UID search</span></button>
            <button data-t="add" onclick="showTab('add')"><svg class="ic"><use href="#i-add"/></svg><span>Add New Stock</span></button>
            <button data-t="ret" onclick="showTab('ret')"><svg class="ic"><use href="#i-swap"/></svg><span>Returns</span></button>
            <button data-t="used" onclick="showTab('used')"><svg class="ic"><use href="#i-swap"/></svg><span>Used IDs</span></button>
            <button data-t="money" onclick="showTab('money')"><svg class="ic"><use href="#i-coin"/></svg><span>Money</span></button>
            <button data-t="chk" onclick="showTab('chk')"><svg class="ic"><use href="#i-check"/></svg><span>UID checker</span></button>
            <button data-t="sec" onclick="showTab('sec')"><svg class="ic"><use href="#i-gear"/></svg><span>Settings</span></button>
        </nav>
        <div class="sfoot">Remaining IDs<b id="sbAv">0</b><span class="uline">Used stock: <b id="sbUsed" style="display:inline;font-size:14px">-</b></span><div class="meter" id="meter2"><i></i></div></div>
        <button type="button" class="logout rep hidden" id="navUpd" onclick="showTab('sec');fbCheckUpdate(true)"><svg class="ic"><use href="#i-refresh"/></svg>Check for updates</button>
        <button type="button" class="logout rep" onclick="shareReport()"><svg class="ic"><use href="#i-share"/></svg>Share today's report</button>
        <button type="button" class="logout" onclick="logoutBtn()"><svg class="ic"><use href="#i-logout"/></svg>Logout</button>
    </aside>

    <div class="content">
        <header class="top">
            <button type="button" class="logo mlogo menubtn" onclick="toggleMenu()" aria-label="Menu"><svg class="ic"><use href="#i-menu"/></svg></button>
            <div><h1 id="pgT">Sell</h1><p id="pgS"></p></div>
            <span class="sync" id="syncAge"></span>
            <span class="pill" id="pill">-</span>
      <span class="pill u hidden" id="pillU"></span>
            <button type="button" class="rfbtn" id="rfBtn" onclick="refreshNow()" title="Refresh from sheet" aria-label="Refresh"><svg class="ic"><use href="#i-refresh"/></svg></button>
            <button class="icbtn" onclick="lockApp()" title="Lock" aria-label="Lock"><svg class="ic"><use href="#i-lock"/></svg></button>
        </header>

        <main>
            <div class="verwarn hidden" id="pinWarn"><b>You are still using the default PIN.</b> Anyone who knows it can open your IDs.<br><button type="button" class="btn sm ghost" style="margin-top:8px" onclick="showTab('sec')">Change PIN now</button></div>
            <div class="verwarn hidden" id="verWarn"><b>Your Google Sheet script is old.</b> Passwords, Returns and categories will not work correctly until you update it: open the sheet, Extensions, Apps Script, paste the latest Code.gs, then Deploy, Manage deployments, Edit, New version, Deploy.<div id="verInfo" style="margin-top:6px;opacity:.85"></div><button type="button" class="btn sm ghost" style="margin-top:8px" onclick="showTab('sec')">Open Settings, Check connection</button></div>
            <section data-tab="sell" class="kpis2">
                <div class="hero" id="kMain">
                    <div class="gauge" id="gauge"><b id="gaugePc">0%</b></div>
                    <div><span>Remaining stock</span><b id="sAv">0</b></div>
                    <div class="hr"><span>Total IDs ever</span><b id="sTot">0</b></div>
                    <div class="hbar"><i id="heroBar"></i></div>
                </div>
                <div class="sc">
                    <div class="sr"><div class="sl sold">Sold</div>
                        <div class="c"><b id="sToday">0</b><span>Today</span></div>
                        <div class="c"><b id="sMonth">0</b><span>This month</span></div>
                        <div class="c"><b id="sSold">0</b><span>Total</span></div></div>
                    <div class="sr"><div class="sl earn">Earned</div>
                        <div class="c"><b id="eToday">0</b><span>Today</span></div>
                        <div class="c"><b id="eMonth">0</b><span>This month</span></div>
                        <div class="c"><b id="eAll">0</b><span>Total</span></div></div>
                </div>
            </section>

            <div class="g2" data-tab="sell">
                <section class="card">
                    <h3>Give IDs to customer</h3>
                    <p class="sub">That many IDs are taken from stock and marked as Sold.</p>
                    <div class="row3">
                        <div class="field"><label for="cust">Customer name</label><div class="ddwrap"><input id="cust" autocomplete="off" autocapitalize="words" spellcheck="false" enterkeyhint="next" maxlength="60" placeholder="e.g. Ali Khan" oninput="drawNames()" onblur="hideNameDd()"><div class="namedd hidden" id="nameDd" role="listbox"></div></div></div>
                        <div class="field"><label for="qty">Quantity</label><input id="qty" type="number" inputmode="numeric" min="1" placeholder="50" oninput="updTot()"></div>
                        <div class="field"><label for="rate">Rate per ID</label><input id="rate" type="number" inputmode="decimal" min="0" placeholder="0" oninput="updTot()"></div>
                    </div>
                    <div class="field"><label for="waNum">WhatsApp number (optional)</label><input id="waNum" type="tel" inputmode="tel" autocomplete="off" placeholder="03xx xxxxxxx" oninput="this.dataset.auto=''"></div>
          <div class="rep hidden" id="repHint"></div>
                    <div class="nchips" id="nchips"></div>
                    <label>Which IDs?</label>
                    <div class="seg s3" id="seg">
                        <button type="button" class="on" data-m="normal" onclick="setMode('normal')"><svg class="ic"><use href="#i-clock"/></svg><b>Normal</b><small>Oldest IDs first</small></button>
                        <button type="button" data-m="fresh" onclick="setMode('fresh')"><svg class="ic"><use href="#i-zap"/></svg><b>Fresh</b><small>Newest added IDs</small></button><button type="button" data-m="mix" onclick="setMode('mix')"><svg class="ic"><use href="#i-swap"/></svg><b>Mix</b><small>Old top, fresh bottom</small></button>
                    </div>
                    <div class="field hidden" id="mixBox"><label for="mixN">Fresh IDs (the rest are old)</label><input id="mixN" type="number" inputmode="numeric" min="0" placeholder="e.g. 20" oninput="updTot()"><div class="chips" style="margin:8px 0 0"><button type="button" class="chip" onclick="mixPct(25)">25%</button><button type="button" class="chip" onclick="mixPct(50)">50%</button><button type="button" class="chip" onclick="mixPct(75)">75%</button></div><div class="selinfo" id="mixInfo" style="margin:8px 0 0"></div></div>
          <div class="cmp">
                        <div class="field dpbig hidden" id="gpDp"><label>Profile photo (DP)</label><div class="opts" id="selDpS" role="radiogroup" aria-label="DP"></div></div>
                        <div class="field" id="gpTy"><label>Names type</label><div class="opts" id="selTyS" role="radiogroup" aria-label="Names type"></div></div>
                        <div class="field" id="gpGe"><label>Gender</label><div class="opts" id="selGeS" role="radiogroup" aria-label="Gender"></div></div>
                        <div class="fpair">
                            <div class="field hidden" id="gpPg"><label>Page</label><div class="opts" id="selPgS" role="radiogroup" aria-label="Page"></div></div>
                            <div class="field hidden" id="gpFa"><label>2FA</label><div class="opts" id="selFaS" role="radiogroup" aria-label="2FA"></div></div>
                            <div class="field hidden" id="gpFk"><label>Cookies</label><div class="opts" id="selFkS" role="radiogroup" aria-label="Cookies"></div></div>
                        </div>
                    </div>
                    <div class="selinfo" id="selInfo"></div>
                    <div class="chips">
                        <button class="chip" data-q="10" onclick="setQty(10)">10</button><button class="chip" data-q="25" onclick="setQty(25)">25</button>
                        <button class="chip" data-q="50" onclick="setQty(50)">50</button><button class="chip" data-q="100" onclick="setQty(100)">100</button>
                        <button class="chip" data-q="500" onclick="setQty(500)">500</button><button class="chip" onclick="setQty(-1)">Max</button><span class="tot" id="tot"></span>
                    </div>
                    <div class="sumline" id="sumLine"></div>
                    <button class="btn" id="sellBtn" onclick="sell()">Get IDs</button>
                    <div class="err" id="sellErr"></div>
                    <button type="button" class="btn ghost hidden" id="lastBtn" style="margin-top:8px" onclick="showModal('resModal')"><svg class="ic"><use href="#i-eye"/></svg>Show last IDs again</button>

                </section>
                <div class="stack">
                    <section class="card"><h3>Last 7 days</h3><p class="sub">IDs sold per day</p><div class="bars" id="chart"></div></section>
                    <section class="card"><h3>Stock by category</h3><p class="sub">Remaining IDs. Older untagged IDs are counted under Mix / Mix.</p><div class="selinfo" id="catLowInfo" style="margin:0 0 8px"></div><div id="cgrid"></div><div class="selinfo" id="flagInfo" style="margin:12px 0 0"></div></section>
                    <section class="card"><h3>Stock level</h3><p class="sub" id="stTxt"></p><div class="meter" id="meter"><i></i></div></section>
                </div>
            </div>

            <section class="card hidden" data-tab="orders">
                <h3>Orders</h3><p class="sub">Filter by date or customer, export CSV, or undo a wrong order.</p>
                <div class="filters">
                    <input id="fFrom" type="date" aria-label="From date"><input id="fTo" type="date" aria-label="To date">
                    <input id="fCust" placeholder="Customer name" aria-label="Customer">
                    <button class="btn sm" onclick="loadHistory()"><svg class="ic"><use href="#i-filter"/></svg>Filter</button>
                    <button class="btn sm ghost" onclick="exportCsv()"><svg class="ic"><use href="#i-down"/></svg>CSV</button>
                </div>
                <div class="mrow"><div class="field"><label for="fMonth">Month</label><input type="month" id="fMonth" onchange="ordMonth(this.value)"></div></div>
        <div class="chips" id="ordQuick"><button type="button" class="chip" onclick="ordRange(&quot;today&quot;)">Today</button><button type="button" class="chip" onclick="ordRange(&quot;yday&quot;)">Yesterday</button><button type="button" class="chip" onclick="ordRange(&quot;week&quot;)">Last 7 days</button><button type="button" class="chip" onclick="ordRange(&quot;month&quot;)">This month</button><button type="button" class="chip" onclick="ordRange(&quot;all&quot;)">All</button></div>
                <div class="selinfo" id="ordSum"></div>
                <div class="hist" id="hist"></div>
            </section>

            <section class="card hidden" data-tab="cust">
                <h3>Customers</h3><p class="sub">Top buyers first.</p><div class="mrow"><div class="field"><label for="cMonth">Month</label><input type="month" id="cMonth" onchange="loadCust()"></div><button type="button" class="mini" onclick="$('cMonth').value='';loadCust()">All time</button></div><div class="opts sm" id="cSrc" style="margin-bottom:10px"><button type="button" class="opt on" data-v="main" onclick="cSrc('main')">Main</button><button type="button" class="opt" data-v="used" onclick="cSrc('used')">Used</button><button type="button" class="opt" data-v="all" onclick="cSrc('all')">All</button></div>
        <div class="field"><input id="custQ" placeholder="Search customer" oninput="drawCust()" aria-label="Search customer"></div><div class="hist" id="custList"></div>
            </section>

            <section class="card hidden" data-tab="find">
                <h3>UID search</h3><p class="sub">Enter any UID to see which customer got it, or whether it is still in stock.</p>
                <div class="row"><div class="field"><input id="fUid" placeholder="UID" aria-label="UID"></div><button class="btn" style="height:50px" onclick="findUid()"><svg class="ic"><use href="#i-search"/></svg>Search</button></div>
                <div class="found hidden" id="fRes"></div>
            </section>

            <section class="card hidden" data-tab="find">
                <h3>Bulk UID check</h3><p class="sub">Paste many UIDs to see which are in stock, sold, used, bad or missing.</p>
                <div class="field"><textarea id="bkTxt" placeholder="Paste one UID per line"></textarea></div>
                <button class="btn" id="bkBtn" onclick="bulkCheck()">Check all</button>
                <div class="err" id="bkErr"></div>
                <div class="achips" id="bkSum"></div>
                <div class="uids" id="bkOut" style="margin-top:10px;max-height:300px"></div>
                <div class="acts" style="margin-top:10px"><button class="btn sm" onclick="copyText($('bkOut').textContent)">Copy result</button><button class="btn sm ghost" onclick="bkCopyMissing()">Copy not found</button></div>
            </section>

            <section class="card hidden" data-tab="add" style="max-width:720px">
                <div class="ahead">
                    <div><h3>Add New Stock</h3><p class="sub" style="margin:2px 0 0">Pick a category, paste the IDs, done.</p></div>
                    <span class="cbadge" id="addInfo"></span>
                </div>
                <div class="err hidden" id="addWarn" style="margin:0 0 10px">Sheet script is old. Deploy the latest Code.gs, otherwise categories are not saved.</div>
                <div class="field"><label>Add to</label><div class="opts sm" id="addToS" role="radiogroup" aria-label="Add to"></div></div>
<div class="cmp"><div class="field"><label>Names type</label><div class="opts" id="addTyS" role="radiogroup" aria-label="Names type"></div></div>
                    <div class="field"><label>Gender</label><div class="opts" id="addGeS" role="radiogroup" aria-label="Gender"></div></div>
                </div>
                <div class="field"><label>Each line also contains</label>
                    <div class="opts sm" id="addFields"></div>
                    <div class="fmtbox" id="fmtBox"></div></div>
                <div class="field" id="pwSame"><input id="addPass" oninput="cnt()" type="text" autocomplete="off" autocapitalize="off" spellcheck="false" placeholder="Same password for every ID (optional)"></div>
                <div class="field"><input id="addSup" maxlength="40" autocomplete="off" placeholder="Supplier name (optional)"></div>
                <div class="field"><label>Profile photo (DP) of this batch</label><div class="opts sm" id="addDpS" role="radiogroup" aria-label="DP"></div></div>
                <div class="field"><label>Page</label><div class="opts sm" id="addFlagS"></div></div>
                <div class="hint"><svg class="ic"><use href="#i-check"/></svg>New IDs always go to the bottom, in the order you paste them: first line = oldest (upper), last line = freshest (bottom).</div>
                <div class="lbrow"><label for="addTxt">UIDs</label>
                    <div class="tools"><button type="button" class="mini" onclick="pasteIds()"><svg class="ic"><use href="#i-copy"/></svg>Paste</button><button type="button" class="mini" onclick="clearIds()"><svg class="ic"><use href="#i-x"/></svg>Clear</button></div></div>
                <textarea id="addTxt" placeholder="Paste one UID per line" oninput="cnt()"></textarea>
                <div class="achips" id="addChips"></div>
                <div class="pvbox hidden" id="addPv"></div>
                <label class="chk"><input type="checkbox" id="addBad" onchange="cnt()">Also re-add IDs that were marked Bad</label>
                <button class="btn" id="addBtn" onclick="addStock()"></button>
                <div class="err" id="addErr"></div>
            </section>

            <section class="card hidden" data-tab="add" style="max-width:720px">
        <h3>Edit existing IDs</h3><p class="sub">Change the category or the DP / Page flag of IDs that are already in stock. "Keep" leaves that part as it is.</p>
        <div class="field"><label>Stock</label><div class="opts sm" id="reStock"></div></div>
        <div class="field"><label>Names type</label><div class="opts" id="reTy"></div></div>
        <div class="field"><label>Gender</label><div class="opts" id="reGe"></div></div>
        <div class="field"><label>Profile photo (DP)</label><div class="opts sm" id="reDp"></div></div>
        <div class="field"><label>Page</label><div class="opts sm" id="rePg"></div></div>
        <div class="lbrow"><label for="reTxt">UIDs</label><div class="tools"><button type="button" class="mini" onclick="reLoadSel()"><svg class="ic"><use href="#i-box"/></svg>Load Sell selection</button><button type="button" class="mini" onclick="$('reTxt').value='';reCnt()"><svg class="ic"><use href="#i-x"/></svg>Clear</button></div></div>
        <textarea id="reTxt" oninput="reCnt()" placeholder="Paste one UID per line"></textarea>
        <div class="selinfo" id="reCnt" style="margin:8px 0 12px">0 UIDs</div>
        <button class="btn" id="reBtn" onclick="reRun()">Apply changes</button>
        <div class="err" id="reErr"></div>
      </section>

      <section class="card hidden" data-tab="ret" style="max-width:720px">
                <h3>Returns &amp; Replacements</h3>
                <p class="sub" id="retSub"></p>
                <div class="field"><label>IDs from</label><div class="opts sm" id="retSrc"><button type="button" class="opt on" data-v="main" onclick="setRetSrc('main')">Main IDs</button><button type="button" class="opt" data-v="used" onclick="setRetSrc('used')">Used IDs</button></div></div>
        <div class="seg" id="retSeg">
                    <button type="button" class="on" data-m="return" onclick="setRet('return')"><svg class="ic"><use href="#i-undo"/></svg><b>Return</b><small>Customer gave IDs back</small></button>
                    <button type="button" data-m="replace" onclick="setRet('replace')"><svg class="ic"><use href="#i-swap"/></svg><b>Replace</b><small>IDs that do not log in</small></button>
                </div>
                <div class="field"><label for="retTxt">UIDs</label>
                    <textarea id="retTxt" placeholder="Paste one UID per line (a password after | is ignored)" oninput="cntRet()"></textarea></div>
                <div class="chips"><span id="retCnt" class="tot" style="margin:0;color:var(--muted)">0 IDs detected</span></div>
                <button class="btn" id="retBtn" onclick="runRet()"></button>
                <div class="err" id="retErr"></div>
                <div class="result hidden" id="retRes">
                    <div class="result-head"><b id="retTitle"></b>
                        <div class="acts">
                            <button class="btn sm" onclick="copyText(RETNEW.join('\n'))"><svg class="ic"><use href="#i-copy"/></svg>Copy new IDs</button>
                            <button class="btn sm ghost" onclick="shareText(RETNEW.join('\n'))"><svg class="ic"><use href="#i-share"/></svg>Share</button>
                            <button class="btn sm ghost" onclick="saveTxt(RETNEW.join('\n'),'replacements')"><svg class="ic"><use href="#i-down"/></svg>.txt</button>
                        </div></div>
                    <div class="uids" id="retOut"></div>
                    <p class="sub" id="retNote" style="margin-top:10px"></p>
                </div>
            </section>

            <section data-tab="used" class="kpis2 hidden">
        <div class="hero" id="uKMain">
          <div class="gauge" id="uGauge"><b id="uGaugePc">0%</b></div>
          <div><span>Remaining used stock</span><b id="uAvH">0</b></div>
          <div class="hr"><span>Total used IDs ever</span><b id="uTotH">0</b></div>
          <div class="hbar"><i id="uHeroBar"></i></div>
        </div>
        <div class="sc">
          <div class="sr"><div class="sl sold">Sold</div>
            <div class="c"><b id="uDToday">0</b><span>Today</span></div>
            <div class="c"><b id="uDMonth">0</b><span>This month</span></div>
            <div class="c"><b id="uDSold">0</b><span>Total</span></div></div>
          <div class="sr"><div class="sl earn">Earned</div>
            <div class="c"><b id="uEToday">0</b><span>Today</span></div>
            <div class="c"><b id="uEMonth">0</b><span>This month</span></div>
            <div class="c"><b id="uEAll">0</b><span>Total</span></div></div>
        </div>
      </section>
      <div class="g2 hidden" data-tab="used">
                <div class="stack">
                    <section class="card">
                        <h3>Sell used IDs</h3><p class="sub">Separate stock. Main stock is not touched.</p>
                        <div class="row3">
                            <div class="field"><label for="uCust">Customer name</label><div class="ddwrap"><input id="uCust" oninput="uDrawNames()" onblur="uHideDd()" autocomplete="off" autocapitalize="words" spellcheck="false" maxlength="60" placeholder="e.g. Ali Khan"><div class="namedd hidden" id="uNameDd" role="listbox"></div></div></div>
                            <div class="field"><label for="uQty">Quantity</label><input id="uQty" oninput="uUpdTot()" type="number" inputmode="numeric" min="1" placeholder="50"></div>
                            <div class="field"><label for="uRate">Rate per ID</label><input id="uRate" oninput="uUpdTot()" type="number" inputmode="decimal" min="0" placeholder="0"></div>
                        </div>
                        <div class="field"><label for="uWaNum">WhatsApp number (optional)</label><input id="uWaNum" type="tel" inputmode="tel" autocomplete="off" placeholder="03xx xxxxxxx" oninput="this.dataset.auto=''"></div>
          <div class="rep hidden" id="uRepHint"></div>
            <div class="seg s3" id="uSeg">
                            <button type="button" class="on" data-m="normal" onclick="uSetMode('normal')"><svg class="ic"><use href="#i-clock"/></svg><b>Normal</b><small>Oldest first</small></button>
                            <button type="button" data-m="fresh" onclick="uSetMode('fresh')"><svg class="ic"><use href="#i-zap"/></svg><b>Fresh</b><small>Newest added</small></button><button type="button" data-m="mix" onclick="uSetMode('mix')"><svg class="ic"><use href="#i-swap"/></svg><b>Mix</b><small>Old top, fresh bottom</small></button>
                        </div>
                        <div class="field hidden" id="uMixBox"><label for="uMixN">Fresh IDs (the rest are old)</label><input id="uMixN" type="number" inputmode="numeric" min="0" placeholder="e.g. 20" oninput="uUpdTot()"><div class="chips" style="margin:8px 0 0"><button type="button" class="chip" onclick="uMixPct(25)">25%</button><button type="button" class="chip" onclick="uMixPct(50)">50%</button><button type="button" class="chip" onclick="uMixPct(75)">75%</button></div><div class="selinfo" id="uMixInfo" style="margin:8px 0 0"></div></div>
            <div id="uSel"></div><div class="selinfo" id="uSelInfo"></div>
            <div class="chips"><button class="chip" data-uq="10" onclick="uSetQty(10)">10</button><button class="chip" data-uq="25" onclick="uSetQty(25)">25</button><button class="chip" data-uq="50" onclick="uSetQty(50)">50</button><button class="chip" data-uq="100" onclick="uSetQty(100)">100</button><button class="chip" data-uq="500" onclick="uSetQty(500)">500</button><button class="chip" onclick="uSetQty(-1)">Max</button><span class="tot" id="uTot"></span></div>
            <div class="sumline" id="uSumLine"></div>
                        <button class="btn" id="uSellBtn" onclick="usedSell()">Get used IDs</button>
                        <div class="err" id="uSellErr"></div>
            <button type="button" class="btn ghost hidden" id="uLastBtn" style="margin-top:8px" onclick="uShowLast()"><svg class="ic"><use href="#i-eye"/></svg>Show last IDs again</button>
                        <div class="result hidden" id="uRes">
                            <div class="result-head"><b id="uResT"></b><div class="acts">
                                <button class="btn sm" onclick="copyText($('uOut').textContent)"><svg class="ic"><use href="#i-copy"/></svg>Copy</button>
                                <button class="btn sm ghost" onclick="saveTxt($('uOut').textContent,'used_ids')"><svg class="ic"><use href="#i-down"/></svg>.txt</button>
                                <button class="btn sm ghost" onclick="shareText($('uOut').textContent)"><svg class="ic"><use href="#i-share"/></svg>Share</button></div></div>
                            <div class="uids" id="uOut"></div>
                        </div>
                    </section>
                    <section class="card"><h3>Add used stock</h3><p class="sub">Same form as Add New Stock: category, DP, page, password, 2FA, cookies and supplier. Goes only into the Used stock.</p><button class="btn" onclick="setAddTo(true);showTab('add')">Open Add New Stock (Used)</button></section>
                </div>
                <div class="stack">
                    <section class="card"><h3>Last 7 days</h3><p class="sub">Used IDs sold per day</p><div class="bars" id="uChart"></div></section>
          <section class="card"><h3>Used stock by category</h3><p class="sub">Remaining used IDs.</p><div id="uCgrid"></div></section>
          <section class="card"><h3>Used stock</h3>
                        <div class="kv"><div><span>Available</span><b id="uAv">0</b></div><div><span>Sold</span><b id="uSold">0</b></div><div><span>Earned</span><b id="uEarn">0</b></div></div></section>
                    <section class="card"><h3>Used orders</h3><div class="mrow" style="margin-top:10px"><div class="field"><label for="uMonth">Month</label><input type="month" id="uMonth" onchange="usedLoad()"></div><button type="button" class="mini" onclick="$('uMonth').value='';usedLoad()">All time</button></div><div class="filters" style="grid-template-columns:1fr 1fr"><input id="uFrom" type="date" aria-label="From date" onchange="uDraw()"><input id="uTo" type="date" aria-label="To date" onchange="uDraw()"></div>
            <div class="chips"><button type="button" class="chip" onclick="uRange('today')">Today</button><button type="button" class="chip" onclick="uRange('yday')">Yesterday</button><button type="button" class="chip" onclick="uRange('week')">Last 7 days</button><button type="button" class="chip" onclick="uRange('month')">This month</button><button type="button" class="chip" onclick="uRange('all')">All</button><button type="button" class="chip" onclick="uCsv()">CSV</button></div>
            <div class="selinfo" id="uSum"></div>
            <div class="field" style="margin-top:10px"><input id="uQ" placeholder="Search customer" oninput="uDraw()" aria-label="Search used orders"></div><div class="hist" id="uList"></div></section>
                </div>
            </div>

            <div class="stack hidden" data-tab="money" id="moneyBox" style="max-width:720px"></div>

            <section class="card hidden" data-tab="chk" style="max-width:720px">
                <h3>UID checker</h3><p class="sub">Paste UIDs and press Check. Each UID is sorted into Live or Dead.</p>
                <div class="lbrow"><label for="ckTxt">UIDs</label><div class="tools"><button type="button" class="mini" onclick="ckLoadStock()"><svg class="ic"><use href="#i-box"/></svg>Load my stock</button><button type="button" class="mini" onclick="ckLoadUsed()"><svg class="ic"><use href="#i-box"/></svg>Load used stock</button><button type="button" class="mini" onclick="ckClear()"><svg class="ic"><use href="#i-x"/></svg>Clear</button></div></div>
                <textarea id="ckTxt" placeholder="Paste one UID per line" oninput="ckCnt()"></textarea>
                <div class="selinfo" id="ckCnt" style="margin:8px 0 12px">0 UIDs</div>
                <div class="acts"><button class="btn" id="ckBtn" style="flex:1" onclick="ckRun()">Check UIDs</button><button class="btn ghost hidden" id="ckStop" style="width:auto" onclick="CKSTOP=1">Stop</button></div>
                <div class="meter hidden" id="ckBar" style="margin-top:12px"><i></i></div>
                <div class="sumline" id="ckProg"></div><div class="err" id="ckErr"></div>
                <div class="hidden" id="ckRes">
                    <div class="ckt" id="ckTiles"></div>
                    <div class="ckwarn hidden" id="ckWarn"></div>
                    <div class="uids" id="ckOut" style="white-space:normal;max-height:320px"></div>
                    <div class="ckact">
                        <button class="btn" onclick="ckCopy()"><svg class="ic"><use href="#i-copy"/></svg>Copy&nbsp;<span id="ckCopyLbl">all with status</span></button>
                        <div class="acts"><button class="btn sm ghost" onclick="ckRemoveDead()"><svg class="ic"><use href="#i-trash"/></svg>Remove dead from stock</button><button class="btn sm ghost" onclick="ckSave()"><svg class="ic"><use href="#i-down"/></svg>.txt</button></div>
                    </div>
                </div>
                <div class="legend"><b>What the results mean</b><br><b style="color:var(--ok)">Live</b>: the account exists. This includes accounts that have no profile photo (normal accounts often have none).<br><b style="color:var(--bad)">Dead</b>: not found, or the profile page is unavailable (removed, disabled, suspended or checkpoint).<br>Under each ID a small note shows why: real photo, no photo and page opens, no photo and not verified, page unavailable, or not found. "Not verified" means Facebook gave no clear answer for a no-photo ID, so it was kept as Live.<br>Tap a tile to filter the list. If Facebook does not answer some IDs, they are listed above the results with a Recheck button.</div>
            </section>

            <div class="stack hidden" data-tab="sec" style="max-width:600px">
                <div class="setsum" id="setSum">
                    <div><span>Google Sheet</span><b id="ssSheet">-</b></div>
                    <div><span>Script</span><b id="ssScript">-</b></div>
                    <div><span>Screenshots</span><b id="ssShot">-</b></div>
                    <div><span>Auto-lock</span><b id="ssLock">-</b></div>
                </div>
                <div class="setsec">Security</div>
                <section class="card setcard" id="secCard">
                    <div class="sethead"><div class="seticon"><svg class="ic"><use href="#i-lock"/></svg></div>
                        <div><h3>Security</h3><p class="sub">Protect the IDs on this phone.</p></div></div>
                    <div class="setbody swlist">
                        <div class="swrow"><div><b>Allow screenshots</b><small id="shotSub"></small></div>
                            <label class="tgl"><input type="checkbox" id="shotChk" onchange="fbSetShots(this.checked)" aria-label="Allow screenshots"><i></i></label></div>
                        <div class="swrow"><div><b>Auto-lock</b><small>Ask for the PIN again after the app was in the background</small></div>
                            <div class="sg" id="alSeg"><button type="button" data-v="0" onclick="fbSetAutoLock(0)">Off</button><button type="button" data-v="1" onclick="fbSetAutoLock(1)">1m</button><button type="button" data-v="5" onclick="fbSetAutoLock(5)">5m</button><button type="button" data-v="15" onclick="fbSetAutoLock(15)">15m</button><button type="button" data-v="30" onclick="fbSetAutoLock(30)">30m</button></div></div>
                        <div class="swrow"><div><b>Low stock alert</b><small>Counter turns orange below this many IDs</small></div>
                            <div class="sg" id="lowSeg"><button type="button" data-v="10" onclick="fbSetLow(10)">10</button><button type="button" data-v="25" onclick="fbSetLow(25)">25</button><button type="button" data-v="50" onclick="fbSetLow(50)">50</button><button type="button" data-v="100" onclick="fbSetLow(100)">100</button><button type="button" data-v="200" onclick="fbSetLow(200)">200</button></div></div>
                        <div class="swrow"><div><b>Clear clipboard after 60s</b><small>Removes copied IDs from the clipboard automatically</small></div>
                            <label class="tgl"><input type="checkbox" id="clipChk" onchange="fbSetClip(this.checked)" aria-label="Clear clipboard"><i></i></label></div>
                        <div class="swrow"><div><b>Lock now</b><small>Ask for the PIN right away</small></div>
                            <button type="button" class="btn sm ghost" onclick="lockApp()"><svg class="ic"><use href="#i-lock"/></svg>Lock</button></div>
                    </div>
                </section>
                <section class="card setcard">
                    <div class="sethead"><div class="seticon"><svg class="ic"><use href="#i-shield"/></svg></div>
                        <div><h3>Change PIN</h3><p class="sub">Works on every device that uses this sheet.</p></div></div>
                    <div class="setbody pinrow">
                        <div class="field"><label for="curP">Current PIN</label><div class="pw"><input id="curP" type="password" inputmode="numeric" autocomplete="off" placeholder="Enter current PIN"><button type="button" class="eye" onclick="eye(this)" aria-label="Show or hide PIN"><svg class="ic"><use href="#i-eye"/></svg></button></div></div>
                        <div class="field"><label for="newP">New PIN</label><div class="pw"><input id="newP" type="password" inputmode="numeric" autocomplete="off" placeholder="4 to 10 digits"><button type="button" class="eye" onclick="eye(this)" aria-label="Show or hide PIN"><svg class="ic"><use href="#i-eye"/></svg></button></div></div>
                        <div class="field"><label for="cnfP">Confirm new PIN</label><div class="pw"><input id="cnfP" type="password" inputmode="numeric" autocomplete="off" placeholder="Type it again"><button type="button" class="eye" onclick="eye(this)" aria-label="Show or hide PIN"><svg class="ic"><use href="#i-eye"/></svg></button></div></div>
                        <div class="hint"><svg class="ic"><use href="#i-check"/></svg>Use 4 to 10 digits. Avoid easy PINs like 1234.</div>
                        <button class="btn" id="pinBtn" onclick="changePin()"><svg class="ic"><use href="#i-shield"/></svg>Save new PIN</button>
                        <div class="err" id="pinErr"></div>
                    </div>
                </section>
                <section class="card setcard"><div class="sethead"><div class="seticon"><svg class="ic"><use href="#i-users"/></svg></div>
                    <div><h3>Staff PIN</h3><p class="sub">A second PIN that can only sell, check UIDs and use Used IDs. It cannot see earnings, orders, stock add or settings. Save it empty to remove it.</p></div></div>
                    <div class="setbody"><div class="field"><label for="stPin">Staff PIN</label><div class="pw"><input id="stPin" type="password" inputmode="numeric" autocomplete="off" placeholder="4 to 10 digits"><button type="button" class="eye" onclick="eye(this)" aria-label="Show or hide PIN"><svg class="ic"><use href="#i-eye"/></svg></button></div></div>
                        <button class="btn" onclick="saveStaffPin()"><svg class="ic"><use href="#i-shield"/></svg>Save staff PIN</button><div class="err" id="stErr"></div></div></section>
                <div class="setsec">Google Sheet</div>
                <section class="card setcard">
                    <div class="sethead"><div class="seticon"><svg class="ic"><use href="#i-check"/></svg></div>
                        <div><h3>Check connection</h3><p class="sub">See which Google Sheet this app is talking to.</p></div></div>
                    <div class="setbody">
                        <button class="btn ghost" id="chkBtn" onclick="checkConn()"><svg class="ic"><use href="#i-refresh"/></svg>Check now</button>
                        <div class="sub" id="chkOut" style="margin-top:12px;line-height:1.7"></div>
                    </div>
                </section>
                <section class="card setcard">
                    <div class="sethead"><div class="seticon sh"><svg class="ic"><use href="#i-sheet"/></svg></div>
                        <div><h3>Google Sheet connection</h3><p class="sub">Every sheet keeps its own stock, orders and PIN.</p></div></div>
                    <div class="setbody">
                        <div class="connbox"><span class="dot"></span><div class="cmeta"><b id="connNow">-</b><span id="connNowUrl"></span></div><span class="tag ok">Active</span></div>
                        <button class="btn ghost" onclick="openConn()"><svg class="ic"><use href="#i-link"/></svg>Manage Google Sheets</button>
                    </div>
                </section>
                <section class="card setcard">
                    <div class="sethead"><div class="seticon"><svg class="ic"><use href="#i-clock"/></svg></div>
                        <div><h3>Activity log</h3><p class="sub">Last 100 actions: sales, stock, returns, PIN changes and wrong PIN tries.</p></div></div>
                    <div class="setbody"><button class="btn ghost" id="audBtn" onclick="auditLoad()"><svg class="ic"><use href="#i-refresh"/></svg>Load log</button>
                        <div class="hist" id="audOut" style="margin-top:12px;max-height:50vh;overflow:auto"></div></div>
                </section>
                <section class="card setcard" id="autoCard"><div class="sethead"><div class="seticon"><svg class="ic"><use href="#i-check"/></svg></div>
            <div><h3>Auto UID check</h3><p class="sub">Checks your stock in the background every night in rounds and reports dead IDs (to Telegram if set up).</p></div></div>
          <div class="setbody"><div class="swlist" style="padding:0"><div class="swrow"><div><b>Move dead IDs to Bad automatically</b><small>Off = they are only reported to you</small></div>
            <label class="tgl"><input type="checkbox" id="abChk" onchange="autoSetBad(this.checked)" aria-label="Auto move dead IDs"><i></i></label></div></div>
            <div class="sub" id="autoInfo" style="margin:8px 0 10px;line-height:1.6">Open to load.</div>
            <div class="acts"><button type="button" class="btn sm ghost" onclick="autoRun()">Check next 100 now</button><button type="button" class="btn sm ghost" onclick="autoSetup()">Turn on nightly check</button><button type="button" class="btn sm ghost hidden" id="autoCopy" onclick="autoCopyDead()">Copy dead IDs</button></div>
            <div class="err" id="autoErr"></div></div></section>
        <section class="card setcard" id="catLowCard"><div class="sethead"><div class="seticon"><svg class="ic"><use href="#i-box"/></svg></div>
            <div><h3>Category low-stock alerts</h3><p class="sub">Set a limit per category. The Sell page warns you and Telegram is told when a category drops below its limit. Empty = off.</p></div></div>
          <div class="setbody"><div id="clGrid"></div><button type="button" class="btn sm" style="margin-top:12px" onclick="catLowSave()">Save alerts</button><div class="err" id="clErr"></div></div></section>
        <section class="card setcard" id="waCard"><div class="sethead"><div class="seticon sh"><svg class="ic"><use href="#i-share"/></svg></div>
            <div><h3>WhatsApp</h3><p class="sub">Messages to customers open in WhatsApp with the text ready; you only press Send. Numbers are saved per customer in the sheet.</p></div></div>
          <div class="setbody"><div class="swlist" style="padding:0">
            <div class="swrow"><div><b>Put the IDs in the message</b><small>UID|password. Off = only the receipt text</small></div><label class="tgl"><input type="checkbox" id="waIdsChk" onchange="waCfg('uvwaids',this.checked?'1':'0')" aria-label="IDs in message"><i></i></label></div>
            <div class="swrow"><div><b>Open WhatsApp after every sale</b><small>Right after you get the IDs</small></div><label class="tgl"><input type="checkbox" id="waAutoChk" onchange="waCfg('uvwaauto',this.checked?'1':'0')" aria-label="Auto open WhatsApp"><i></i></label></div></div>
            <div class="row2" style="margin-top:8px"><div class="field"><label for="waCC">Country code</label><input id="waCC" type="tel" inputmode="numeric" placeholder="92" onchange="waCfg('uvwacc',this.value.replace(/\D/g,'')||'92')"></div>
              <div class="field"><label for="waFoot">Last line of message</label><input id="waFoot" maxlength="120" placeholder="e.g. Shop name" onchange="waCfg('uvwafoot',this.value.trim())"></div></div>
            <div class="hint"><svg class="ic"><use href="#i-check"/></svg>The warranty hours in the message come from Money, Rate by category.</div></div></section>
        <div class="setsec">Data &amp; app</div>
                <section class="card setcard">
                    <div class="sethead"><div class="seticon sh"><svg class="ic"><use href="#i-down"/></svg></div>
                        <div><h3>Backup</h3><p class="sub">Export an encrypted backup of cached stock, sales, pending changes, sheet links and settings. The PIN and 2FA/cookies are not included. Choose a strong backup password.</p></div></div>
                    <div class="setbody">
                        <div class="row2">
                            <button class="btn ghost" onclick="fbBackupExport()"><svg class="ic"><use href="#i-down"/></svg>Export</button>
                            <button class="btn ghost" onclick="document.getElementById('bkFile').click()"><svg class="ic"><use href="#i-refresh"/></svg>Restore</button>
                        </div>
                        <input type="file" id="bkFile" accept=".json,application/json" class="hidden" onchange="fbBackupImport(this)">
                        <div class="err" id="bkMsg"></div>
                    </div>
                </section>
                <section class="card setcard hidden" id="updCard">
                    <div class="sethead"><div class="seticon"><svg class="ic"><use href="#i-refresh"/></svg></div>
                        <div><h3>App updates</h3><p class="sub">Version <b id="verNow">-</b>. The app checks GitHub by itself and downloads new versions in the background.</p></div></div>
                    <div class="setbody">
                        <div class="swlist" style="padding:0 0 12px"><div class="swrow"><div><b>Download in background</b><small>New versions download automatically, you only tap Install</small></div>
                            <label class="tgl"><input type="checkbox" id="adlChk" checked onchange="fbSetAutoDl(this.checked)" aria-label="Download updates in background"><i></i></label></div></div>
                        <div class="verwarn updbar hidden" id="updPanel"></div>
                        <div class="field"><label for="repoIn">GitHub repository (username/repo)</label>
                            <input id="repoIn" placeholder="username/FB-IDs-Vault" autocomplete="off" autocapitalize="off" spellcheck="false" onchange="fbSetRepo(this.value)"></div>
                        <button class="btn ghost" id="updBtn" onclick="fbCheckUpdate(true)"><svg class="ic"><use href="#i-refresh"/></svg>Check for updates</button>
                        <div class="sub" id="updMsg" style="margin-top:12px;line-height:1.6"></div>
                    </div>
                </section>
            </div>
        </main>
    </div>
</div>
<!-- PIN CHANGED -->
<div class="dlg hidden" id="dlg" role="alertdialog" aria-modal="true" aria-labelledby="dT" onclick="if(event.target===this)dlgDone(false)">
    <div class="dbox"><div class="dic" id="dIc">?</div><h3 id="dT"></h3><p id="dM"></p>
        <div class="drow"><button type="button" class="btn ghost" id="dNo" onclick="dlgDone(false)">Cancel</button><button type="button" class="btn" id="dYes" onclick="dlgDone(true)">OK</button></div></div>
</div>
<div class="modal center hidden" id="pinModal" onclick="if(event.target===this)closeModal()" role="dialog" aria-modal="true" aria-labelledby="pmT">
    <div class="sheetbox okbox">
        <div class="okring"><svg class="ic"><use href="#i-check"/></svg></div>
        <h3 id="pmT">PIN changed</h3>
        <p class="sub">Your new PIN is active now. Use it the next time you unlock the app, on every device.</p>
        <button class="btn" onclick="closeModal()">Done</button>
    </div>
</div>
<!-- STOCK ADDED -->
<div class="modal center hidden" id="addModal" onclick="if(event.target===this)closeModal()" role="dialog" aria-modal="true" aria-labelledby="amT">
    <div class="sheetbox okbox">
        <div class="okring"><svg class="ic"><use href="#i-check"/></svg></div>
        <h3 id="amT">Stock add ho gaya</h3>
        <div class="sub" id="amBody" style="text-align:left;line-height:1.8"></div>
        <button class="btn" onclick="closeModal()">Done</button>
    </div>
</div>
<!-- GET IDS RESULT -->
<div class="modal hidden" id="resModal" onclick="if(event.target===this)closeModal()" role="dialog" aria-modal="true" aria-labelledby="resH">
    <div class="sheetbox">
        <div class="mhead">
            <div style="display:flex;gap:12px;align-items:center"><div class="okring sm"><svg class="ic"><use href="#i-check"/></svg></div>
                <div><h3 id="resH">IDs ready</h3><p class="sub" id="resTitle" style="margin:2px 0 0"></p></div></div>
            <button type="button" class="icbtn" onclick="closeModal()" aria-label="Close"><svg class="ic"><use href="#i-x"/></svg></button></div>
        <div class="kv" id="resMeta"></div>
        <div id="result">
            <div class="result-head">
                <div class="acts">
                    <button class="btn sm" id="rcAll" onclick="copyUids()"><svg class="ic"><use href="#i-copy"/></svg>Copy all</button>
                    <button class="btn sm ghost hidden" id="rcIds" onclick="copyIdsOnly(LASTIDS)"><svg class="ic"><use href="#i-copy"/></svg>Copy IDs</button>
                    <button class="btn sm ghost hidden" id="rcPw" onclick="copyPassOnly(LASTIDS)"><svg class="ic"><use href="#i-lock"/></svg>Copy passwords</button>
                    <button class="btn sm ghost hidden" id="rcFa" onclick="copyField(LASTIDS,'a')"><svg class="ic"><use href="#i-shield"/></svg>Copy 2FA</button>
                    <button class="btn sm ghost hidden" id="rcCk" onclick="copyField(LASTIDS,'c')"><svg class="ic"><use href="#i-copy"/></svg>Copy cookies</button>
                    <button class="btn sm ghost" onclick="cutUids()"><svg class="ic"><use href="#i-cut"/></svg>Cut</button>
                    <button class="btn sm" id="rcWa" onclick="waSale()"><svg class="ic"><use href="#i-share"/></svg>WhatsApp</button><button class="btn sm ghost" onclick="shareUids()"><svg class="ic"><use href="#i-share"/></svg>Share</button>
                    <button class="btn sm ghost" onclick="downloadUids()"><svg class="ic"><use href="#i-down"/></svg>.txt</button>
                </div></div>
            <div id="resPw"></div>
            <div class="pwbar hidden" id="pwBar">
                <div class="hint" id="pwBarNote" style="margin:0 0 8px"></div>
                <div class="pwfix" id="pwFixRow"><input id="pwFix" type="text" autocomplete="off" autocapitalize="off" spellcheck="false" placeholder="Password for these IDs"><button type="button" class="btn sm" id="pwFixBtn" onclick="fixPass()">Save password</button></div>
            </div>
            <div class="uids" id="uids"></div>
        </div>
        <button class="btn" style="margin-top:14px" onclick="closeModal()">Done</button>
    </div>
</div>
<!-- ORDER DETAIL -->
<div class="modal hidden" id="ordModal" onclick="if(event.target===this)closeModal()" role="dialog" aria-modal="true" aria-labelledby="odTitle">
    <div class="sheetbox">
        <div class="mhead"><div><h3 id="odTitle"></h3><p class="sub" id="odSub" style="margin:2px 0 0"></p></div><span class="tag" id="odTag"></span>
            <button type="button" class="icbtn" onclick="closeModal()" aria-label="Close"><svg class="ic"><use href="#i-x"/></svg></button></div>
        <div class="kv" id="odMeta"></div>
        <div class="result-head"><b id="odCount"></b>
            <div class="acts">
                <button class="btn sm" id="odAll" onclick="copyText(lines(OD.uids))"><svg class="ic"><use href="#i-copy"/></svg>Copy all</button>
                <button class="btn sm ghost hidden" id="odIds" onclick="copyIdsOnly(OD.uids)"><svg class="ic"><use href="#i-copy"/></svg>Copy IDs</button>
                <button class="btn sm ghost hidden" id="odPw" onclick="copyPassOnly(OD.uids)"><svg class="ic"><use href="#i-lock"/></svg>Copy passwords</button>
                <button class="btn sm ghost hidden" id="odFa" onclick="copyField(OD.uids,'a')"><svg class="ic"><use href="#i-shield"/></svg>Copy 2FA</button>
                <button class="btn sm ghost hidden" id="odCk" onclick="copyField(OD.uids,'c')"><svg class="ic"><use href="#i-copy"/></svg>Copy cookies</button>
                <button class="btn sm ghost" onclick="saveTxt(lines(OD.uids),OD.customer+'_order'+OD.order)"><svg class="ic"><use href="#i-down"/></svg>.txt</button>
                <button class="btn sm ghost" onclick="shareText(lines(OD.uids))"><svg class="ic"><use href="#i-share"/></svg>Share</button>
            </div></div>
        <div id="odPwp"></div>
        <div class="uids od-list" id="odUids"></div>
        <div class="facts" style="margin-top:14px"><button id="odUndo" class="btn sm ghost" onclick="odUndoBtn()"><svg class="ic"><use href="#i-undo"/></svg>Undo this order</button><button id="odRet" class="btn sm" onclick="odRetToggle()"><svg class="ic"><use href="#i-swap"/></svg>Return some IDs</button><button class="btn sm ghost" onclick="odReceipt()"><svg class="ic"><use href="#i-share"/></svg>Receipt</button><button class="btn sm ghost" onclick="odWa()">WhatsApp</button></div>
        <div class="hidden" id="odRetBox" style="margin-top:12px">
            <div class="facts" style="margin-bottom:8px;align-items:center"><button type="button" class="mini" onclick="odRetAll(true)">Select all</button><button type="button" class="mini" onclick="odRetAll(false)">Clear</button><span id="odRetN" style="margin-left:auto;color:var(--muted);font-weight:700;font-size:13px">0 selected</span></div>
            <div class="uids od-list" id="odRetList" style="white-space:normal;max-height:30vh"></div>
            <div class="facts" style="margin-top:10px"><button class="btn sm" onclick="odRetGo(false)">Return to stock</button><button class="btn sm ghost" onclick="odRetGo(true)">Move to Used stock</button></div>
        </div>
    </div>
</div>

<!-- GOOGLE SHEET CONNECTIONS -->
<div class="modal hidden" id="connModal" onclick="if(event.target===this)closeModal()" role="dialog" aria-modal="true" aria-labelledby="connTitle">
    <div class="sheetbox">
        <div class="mhead"><div><h3 id="connTitle">Google Sheets</h3><p class="sub" style="margin:2px 0 0">Connect this app to any Google Sheet that has the FB IDs Vault script.</p></div>
            <button type="button" class="icbtn" onclick="closeModal()" aria-label="Close"><svg class="ic"><use href="#i-x"/></svg></button></div>
        <div class="hist" id="connList"></div>
        <h3 class="mh2">Connect a new sheet</h3>
        <div class="field"><label for="cName">Name (optional)</label><input id="cName" placeholder="e.g. Shop 2" autocomplete="off"></div>
        <div class="field"><label for="cUrl">Web app link (ends with /exec)</label><input id="cUrl" placeholder="https://script.google.com/macros/s/.../exec" autocomplete="off" autocapitalize="off" spellcheck="false" inputmode="url"></div>
        <div class="cmsg" id="connMsg"></div>
        <div class="facts"><button class="btn sm ghost" id="cTest" onclick="testConn()">Test link</button><button class="btn sm" id="cAdd" onclick="addConn()"><svg class="ic"><use href="#i-link"/></svg>Save &amp; connect</button></div>
        <p class="sub" style="margin:16px 0 0">Setup: open your Google Sheet, then Extensions, Apps Script. Paste the FB IDs Vault script (Code.gs), then Deploy, New deployment, Web app, Execute as Me, Who has access Anyone. Copy the link that ends with /exec and paste it above. Default PIN is 006464 (unless it was previously changed). Change it after your first login.</p>
    </div>
</div>

<div class="modal center hidden" id="waModal" onclick="if(event.target===this)closeModal()" role="dialog" aria-modal="true" aria-labelledby="waT">
  <div class="sheetbox">
    <div class="mhead"><div><h3 id="waT">WhatsApp number</h3><p class="sub" style="margin:2px 0 0">For <b id="waName"></b>. It is saved for next time.</p></div>
      <button type="button" class="icbtn" onclick="closeModal()" aria-label="Close"><svg class="ic"><use href="#i-x"/></svg></button></div>
    <div class="field"><label for="waNumIn">Number</label><input id="waNumIn" type="tel" inputmode="tel" autocomplete="off" placeholder="03xx xxxxxxx or +92..."></div>
    <div class="err" id="waErr"></div>
    <div class="facts"><button class="btn sm" onclick="waAskGo(false)">Save &amp; open WhatsApp</button><button class="btn sm ghost" onclick="waAskGo(true)">Share without number</button></div>
  </div>
</div>
<div id="loader" aria-hidden="true"><span class="ring"></span><b id="ldTxt">Syncing</b></div>
<div class="toast" id="toast"></div>

<script>
    const APP_VER = 22; let SCRIPT_VER = 0;
    let LASTIDS = [], LASTMISS = [], PIN = '', LAST = [], LASTNAME = '', MODE = 'normal', ROWS = [];
    const $ = id => document.getElementById(id);
    const ic = n => '<svg class="ic"><use href="#i-' + n + '"/></svg>';
    /* ===== OFFLINE ENGINE: local copy of the sheet + sync queue ===== */
    /* ===== Google Sheet connections: the app can talk to any sheet that has the FB IDs Vault script ===== */
    const DEFAULT_URL = 'https://script.google.com/macros/s/AKfycby_INdVNu3yBg-nMJTPbQSVNysJz738URMbLsW9Zxa_VRoni0d66JtIBu_QfsyOrpA/exec';
    const CACHE_KEYS = ['uvs','uvq','uvp','uv','uvt','uvf','uvl','uvn','uvnames'];
    const rawGet = k => { try { return localStorage.getItem(k); } catch (e) { return null; } };
    function savedConns(){ try{ const l=JSON.parse(rawGet('uvconns')||'[]'); return Array.isArray(l)?l.filter(c=>c&&c.id&&c.url):[]; }catch(e){ return []; } }
    function allConns(){ return [{id:'default',name:'Main sheet',url:DEFAULT_URL,builtin:true}].concat(savedConns()); }
    function activeConn(){ const id=rawGet('uvact')||'default', l=allConns(); return l.find(c=>c.id===id)||l[0]; }
    const APP_URL = activeConn().url;
    let LOW = Number(rawGet('uvlow'))||50;
    let PW_OLD = false, TAGS_OLD = false, CATS = {}, SEL = {ty:'',ge:'',dp:'',pg:'',fa:'',fk:''}, ADDC = {ty:'X',ge:'X'}, LASTERR = '', DB = null, SNAP = null, Q = [], RES = {}, ONLINE = false, SP = Promise.resolve(), LASTPULL = 0;
    var _nm=null, SIG='', LASTFULL=0;   // names cache, server change-signature, time of last full download
    const LS = {
      get: k => { try { return JSON.parse(localStorage.getItem(k)); } catch (e) { return null; } },
      set: (k, v) => {
        try { localStorage.setItem(k, JSON.stringify(v)); }
        catch (e) { toast('Browser storage is full; checking offline backup'); }
        if (k === 'uvs' || k.indexOf('uvs_') === 0 || k === 'uvq' || k.indexOf('uvq_') === 0) idbWrite(k, v);
      }
    };

    /* Durable offline mirror. localStorage keeps the existing synchronous app logic;
       IndexedDB is a second copy for larger stock snapshots and queued changes. */
    const OFFLINE_DB = 'fbids-vault-offline-v2';
    let _idbPromise = null;
    function openOfflineDB() {
      if (!('indexedDB' in window)) return Promise.resolve(null);
      if (!_idbPromise) _idbPromise = new Promise(resolve => {
        try {
          const req = indexedDB.open(OFFLINE_DB, 1);
          req.onupgradeneeded = () => {
            const db = req.result;
            if (!db.objectStoreNames.contains('cache')) db.createObjectStore('cache');
          };
          req.onsuccess = () => resolve(req.result);
          req.onerror = () => resolve(null);
          req.onblocked = () => resolve(null);
        } catch (e) { resolve(null); }
      });
      return _idbPromise;
    }
    async function idbWrite(key, value) {
      const db = await openOfflineDB(); if (!db) return;
      try {
        await new Promise(resolve => {
          const tx = db.transaction('cache', 'readwrite');
          tx.objectStore('cache').put(value, key);
          tx.oncomplete = tx.onerror = tx.onabort = () => resolve();
        });
      } catch (e) {}
    }
    async function idbRead(key) {
      const db = await openOfflineDB(); if (!db) return null;
      try {
        return await new Promise(resolve => {
          const req = db.transaction('cache', 'readonly').objectStore('cache').get(key);
          req.onsuccess = () => resolve(req.result === undefined ? null : req.result);
          req.onerror = () => resolve(null);
        });
      } catch (e) { return null; }
    }
    async function restoreOfflineCache() {
      const sKey='uvs_'+activeConn().id, localSnap=LS.get(sKey)||LS.get('uvs'), qKey='uvq_'+activeConn().id;
      let localQueue = LS.get(qKey);
      if (!Array.isArray(localQueue)) localQueue = LS.get('uvq');
      if (!localSnap) {
        let saved = await idbRead(sKey);
        if (!saved) saved = await idbRead('uvs');
        if (saved) { SNAP = saved; LS.set(sKey, saved); LS.set('uvs', saved); }
      }
      if (!Array.isArray(localQueue)) {
        let saved = await idbRead(qKey);
        if (!Array.isArray(saved)) saved = await idbRead('uvq');
        if (Array.isArray(saved)) { Q = saved; LS.set(qKey, saved); LS.set('uvq', saved); }
      }
    }
    // Keep unsynced operations attached to their own Google Sheet connection.
    function saveQueue(){ LS.set('uvq', Q); LS.set('uvq_'+activeConn().id, Q); }
    const newId = () => 'o' + Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
    function nextN(){let n=1;try{n=Number(localStorage.getItem('uvn')||0)+1}catch(e){}try{localStorage.setItem('uvn',n)}catch(e){}return n}
    const TYPES=[['E','English'],['M','Muslim'],['H','Hindu'],['X','Mix']], GENS=[['M','Male'],['F','Female'],['X','Mix']];
    const catOf=u=>(DB&&DB.tags&&DB.tags[u])||'XX';
    /* 2FA key + cookies are not in the sheet snapshot (too big); they are loaded when an order is opened/copied and kept here */
    const XC={}, UP={}, UF={};
    const flOf=u=>(DB&&DB.fl&&DB.fl[u])||UF[u]||'';
    const hasX=u=>/[AK]/.test(flOf(u));
    const fmtLite=u=>(DB&&DB.pw&&DB.pw[u])?u+'|'+DB.pw[u]:u;
    const fmt=u=>{const p=(DB&&DB.pw&&DB.pw[u])||UP[u]||'',x=XC[u];if(!p&&!x)return u;const arr=[u,p,x?x[0]:'',x?x[1]:''];while(arr.length>1&&!arr[arr.length-1])arr.pop();return arr.join('|')};   // UID|password|2FA|cookies
    async function ensureX(uids){
      const need=uids.filter(u=>hasX(u)&&!XC[u]);
      for(let i=0;i<need.length;i+=400){
        try{const r=await net({action:'getx',uids:need.slice(i,i+400)});if(r&&r.ok)Object.assign(XC,r.x||{});else{toast((r&&r.error)||'Could not load 2FA / cookies');return}}
        catch(e){toast('Needs internet to load 2FA / cookies');return}
      }
    }
    async function copyField(a,w){await ensureX(a);const i=w==='a'?0:1,out=a.map(u=>(XC[u]&&XC[u][i])||'').filter(Boolean);out.length?copyText(out.join('\n')):toast('Nothing to copy')}
    const FK={dp:'D',pg:'P',fa:'A',fk:'K'}, FLN={dp:['DP','No DP'],pg:['Page','No page'],fa:['2FA','No 2FA'],fk:['Cookies','No cookies']};
    const selActive=s=>!!(s.ty||s.ge||s.dp||s.pg||s.fa||s.fk);
    const selMatch=(u,s)=>{if(!catMatch(u,s.ty,s.ge))return false;const f=flOf(u);for(const k in FK){const v=s[k],h=f.indexOf(FK[k])>=0;if((v==='y'&&!h)||(v==='n'&&h))return false}return true};
    function calcCounts(){   // ONE pass over the stock gives every count the Sell filters need
      const FLD=['ty','ge','dp','pg','fa','fk'], W={}, S={}; FLD.forEach(f=>{W[f]={};S[f]={}});
      let sel=0;
      DB.stock.forEach(u=>{
        const c=catOf(u),f=flOf(u),v={ty:c[0],ge:c[1],dp:f.indexOf('D')>=0?'y':'n',pg:f.indexOf('P')>=0?'y':'n',fa:f.indexOf('A')>=0?'y':'n',fk:f.indexOf('K')>=0?'y':'n'};
        let mm=0,mf='';
        for(let i=0;i<6;i++){const k=FLD[i];W[k][v[k]]=(W[k][v[k]]||0)+1;W[k]['']=(W[k]['']||0)+1;if(SEL[k]&&SEL[k]!==v[k]){mm++;mf=k}}
        if(mm===0){sel++;for(let i=0;i<6;i++){const k=FLD[i];S[k][v[k]]=(S[k][v[k]]||0)+1;S[k]['']=(S[k]['']||0)+1}}
        else if(mm===1){S[mf][v[mf]]=(S[mf][v[mf]]||0)+1;S[mf]['']=(S[mf]['']||0)+1}
      });
      return{W,S,sel};
    }
    const availN=s=>DB.stock.reduce((n,u)=>n+(selMatch(u,s)?1:0),0);
    function selFull(s){const p=[catName(s.ty,s.ge)];for(const k in FK)if(s[k])p.push(FLN[k][s[k]==='y'?0:1]);return p.join(', ')}
    const ADDF={dp:false,pg:false}; var ADDU=false; function setAddTo(v){ADDU=!!v;drawCats()}
    function addFlags(){return (ADDF.dp?'D':'')+(ADDF.pg?'P':'')}
    function togAddF(k){ADDF[k]=!ADDF[k];drawCats()}
    function setAddDp(v){ADDF.dp=!!v;drawCats();try{cnt()}catch(e){}}
    function addFl(u,f){if(!f)return;let t=DB.fl[u]||'';for(const ch of f)if(t.indexOf(ch)<0)t+=ch;DB.fl[u]=t}
    const lines=a=>a.map(fmt).join('\n');
    function parseEntries(text,fields){   // fields = which columns follow the UID, in order: 'p' password, 'a' 2FA, 'c' cookies (returns [[uid,pass,auth,cookie]])
      const m=new Map(); fields=fields||[];
      String(text||'').split(/\r?\n/).forEach(l=>{l=l.trim();if(!l)return;
        if(fields.length){
          let u,v=['','',''];
          if(/[|\t]/.test(l)){const x=l.split(/[|\t]/);u=x[0].trim();fields.forEach((f,i)=>{v['pac'.indexOf(f)]=(i===fields.length-1?x.slice(i+1).join('|'):(x[i+1]||'')).trim()})}
          else if(fields.length===1){const x=l.match(/^(\S+?)(?:[\s,;:]+(.+))?$/);if(!x)return;u=x[1];v['pac'.indexOf(fields[0])]=(x[2]||'').trim()}
          else u=l.split(/[\s,;]+/)[0];
          if(u&&!m.has(u))m.set(u,[u,v[0],v[1],v[2]])}
        else l.split(/[\s,;]+/).forEach(u=>{if(u&&!m.has(u))m.set(u,[u,'','',''])})});
      return Array.from(m.values());
    }
    const catMatch=(u,ty,ge)=>{const c=catOf(u);return(!ty||c[0]===ty)&&(!ge||c[1]===ge)};
    const cc=(c,ty,ge)=>{let n=0;for(const k in c)if((!ty||k[0]===ty)&&(!ge||k[1]===ge))n+=c[k];return n};
    const catName=(ty,ge)=>(ty?TYPES.find(x=>x[0]===ty)[1]:'Any name')+', '+(ge?GENS.find(x=>x[0]===ge)[1]:'any gender');
    function index(){
      _nm=null; DB.set=new Set(DB.stock); DB.sold={};
      DB.sales.forEach(x=>{if(x.status!=='Undone')x.uids.forEach(u=>{DB.sold[u]=x})});
    }
    function applyOp(op){
    if(op.used)return;
    if(op.t==='add'){if(op.pws)Object.assign(DB.pw,op.pws);const rc=op.cat&&op.cat!=='XX',nw=[],bf=String(op.flags||'');op.uids.forEach(u=>{if(DB.sold[u])return;if(!DB.set.has(u)){nw.push(u);DB.set.add(u)}if(rc)DB.tags[u]=op.cat;const x=op.xs&&op.xs[u];addFl(u,bf+(x&&x[0]?'A':'')+(x&&x[1]?'K':''))});DB.stock=DB.stock.concat(nw)}   /* one order: always at the bottom */
      else if(op.t==='sell'){
        const take=new Set(op.uids); DB.stock=DB.stock.filter(u=>!take.has(u));
        DB.sales.push({order:'P'+op.n,date:op.date,customer:op.customer,qty:op.uids.length,rate:op.rate,amount:op.rate*op.uids.length,uids:op.uids.slice(),mode:op.mode==='Mix'?'Mix:'+(op.freshN||0):op.mode,status:'Pending',opId:op.id});
      }
      index();
    }
    const setH=(id,h)=>{const e=$(id);if(e&&e.__h!==h){e.__h=h;e.innerHTML=h}};
    function rebuild(){
      const s=SNAP||{stock:[],sales:[],bad:[]};
      DB={stock:s.stock.slice(),sales:s.sales.slice(),bad:s.bad||[],tags:Object.assign({},s.tags||{}),pw:Object.assign({},s.pw||{}),fl:Object.assign({},s.fl||{})}; index();
      Q.forEach(applyOp);
    }
    const netMode=()=>(typeof google!=='undefined'&&google.script&&google.script.run)?'page':'link';
    let BUSY=0, LT=0;
    const LDL={sync:'Syncing with sheet',sell:'Getting your IDs',add:'Adding stock',undo:'Undoing order',returns:'Returning IDs',replacemany:'Replacing IDs',replace:'Replacing ID',setpass:'Saving password',changepin:'Changing PIN',about:'Checking connection'};
    function busy(d,a){BUSY=Math.max(0,BUSY+d);clearTimeout(LT);if(BUSY>0){const t=$('ldTxt');if(t&&a)t.textContent=LDL[a]||'Working';LT=setTimeout(()=>$('loader').classList.add('on'),120)}else $('loader').classList.remove('on')}
    async function net(req){const bg=req&&(req.action==='sync'||req.action==='sell');if(!bg)busy(1,req&&req.action);try{return await net0(req)}finally{if(!bg)busy(-1)}}   // sheet sync runs silently in the background (no capsule)
    function netPage(req){   // opened from the Apps Script web page: talk to this same deployment, no link needed
      return new Promise(function(res,rej){
        google.script.run.withSuccessHandler(function(r){
          if(req.action==='sync'&&!(req.ops&&req.ops.length)){var s=JSON.stringify(r);if(s===window.__lastSync){res({same:true});return}window.__lastSync=s}
          res(r)}).withFailureHandler(function(e){rej(new Error((e&&e.message)||String(e)))}).api(Object.assign({},req,{pin:PIN}));
      });
    }
    async function net0(req){
      if(netMode()==='page')return netPage(req);
      const c=new AbortController(), t=setTimeout(()=>c.abort(),60000);
      try{
        const r=await fetch(APP_URL,{method:'POST',redirect:'follow',headers:{'Content-Type':'text/plain;charset=utf-8'},body:JSON.stringify(Object.assign({},req,{pin:PIN})),signal:c.signal});
        const txt=await r.text();
        if(req.action==='sync'&&!(req.ops&&req.ops.length)){if(txt===window.__lastSync)return{same:true};window.__lastSync=txt}
        try{return JSON.parse(txt)}catch(x){throw new Error('Server did not return data. Check that web app access is Anyone and the latest version is deployed.')}
      }finally{clearTimeout(t)}
    }
    async function doSync(){
      const sent=Q.slice();
      try{
        const r=await net({action:'sync',ops:sent,sig:(!sent.length&&SIG&&Date.now()-LASTFULL<300000)?SIG:''});
        if(r.same){LASTPULL=Date.now();ONLINE=true;return{}}   // nothing changed: skip parse, save and rebuild
        if(!r.ok){if(!$('app').classList.contains('hidden'))toast(r.error);return{err:r.error}}
        const results=Array.isArray(r.res)?r.res:[];
        const ack=new Set();
        results.forEach(x=>{
          const id=String(x.id), prev=RES[id];
          RES[id]=x;
          if(x.ok)ack.add(id);
          if(x.x)Object.assign(XC,x.x);
          if(!x.ok&&(!prev||prev.error!==x.error))toast('Sync pending: '+(x.error||'operation failed'));
        });
        // Never discard an operation unless the server confirms it was applied (or already applied).
        Q=Q.filter(op=>!ack.has(String(op.id))); saveQueue();
        TAGS_OLD=!!(r.snap&&r.snap.tags===undefined); PW_OLD=!!(r.snap&&r.snap.pw===undefined); SCRIPT_VER=(r.snap&&r.snap.ver)||0; SNAP=r.snap; LS.set('uvs',SNAP); LS.set('uvs_'+activeConn().id,SNAP); SIG=r.sig||''; LASTFULL=Date.now(); LASTPULL=Date.now(); ONLINE=true; rebuild();
        return{};
      }catch(e){ONLINE=false;window.SYNCFAIL=Date.now();LASTERR=String((e&&e.message)||e);return{net:true}}
    }
    let BGN=0;
    function sync(){const b=$('rfBtn');BGN++;if(b)b.classList.add('bg');const p=SP.then(doSync);SP=p;const done=()=>{if(--BGN<=0&&b)b.classList.remove('bg')};p.then(done,done);return p}
    function stats(){
      const t0=new Date();t0.setHours(0,0,0,0);
      const T=t0.getTime(), m0=new Date(t0.getFullYear(),t0.getMonth(),1).getTime();
      let today=0,month=0,eT=0,eM=0,eA=0,sold=0;
      const last7=[];for(let i=6;i>=0;i--){const d=new Date(t0);d.setDate(d.getDate()-i);last7.push({k:d.getTime(),l:d.toLocaleDateString('en-US',{weekday:'short'}),n:0})}
      DB.sales.forEach(x=>{
        if(x.status==='Undone')return;
        const n=x.uids.length,a=Number(x.amount)||0; sold+=n; eA+=a;
        if(x.date>=m0){month+=n;eM+=a;if(x.date>=T){today+=n;eT+=a}}
        const dd=new Date(x.date);dd.setHours(0,0,0,0);const y=last7.find(z=>z.k===dd.getTime());if(y)y.n+=n;
      });
      const bc={};DB.stock.forEach(u=>{const c=catOf(u);bc[c]=(bc[c]||0)+1});CATS=bc;
      const av=DB.stock.length;
      return{available:av,sold,total:av+sold,today,month,earnToday:eT,earnMonth:eM,earnAll:eA,last7,low:av<LOW,lowAt:LOW,pending:Q.length,online:ONLINE,defPin:!!(SNAP&&SNAP.defPin),role:(SNAP&&SNAP.role)||'owner'};
    }
    const fmtD=(t,full)=>new Date(t).toLocaleString('en-GB',full?{day:'2-digit',month:'short',year:'numeric',hour:'2-digit',minute:'2-digit',hour12:true}:{day:'2-digit',month:'short',year:'numeric'});
    function localSell(q){
      const customer=String(q.customer||'').trim(), qty=Number(q.qty), rate=(q.rate===''||q.rate==null)?0:Number(q.rate), fresh=q.mode==='fresh';
      if(!customer)return{ok:false,error:'Enter customer name'};
      if(!Number.isInteger(qty)||qty<1)return{ok:false,error:'Enter a valid quantity'};
      if(qty>1500)return{ok:false,error:'Maximum 1500 IDs per order'};
      if(!Number.isFinite(rate)||rate<0||rate>1000000000)return{ok:false,error:'Rate must be a valid non-negative amount'};
      const sl={ty:q.ty||'',ge:q.ge||'',dp:q.dp||'',pg:q.pg||'',fa:q.fa||'',fk:q.fk||''}, pool=selActive(sl)?DB.stock.filter(u=>selMatch(u,sl)):DB.stock;
      if(pool.length<qty)return{ok:false,error:'Only '+pool.length+' IDs left'+(selActive(sl)?' in this selection':'')+', '+qty+' requested'};
      const mix=q.mode==='mix',F=mix?Number(q.freshN):0; if(mix&&(!Number.isInteger(F)||F<0||F>qty))return{ok:false,error:'Fresh count must be between 0 and the quantity'};
    const uids=fresh?pool.slice(pool.length-qty):mix?pool.slice(0,qty-F).concat(F?pool.slice(pool.length-F):[]):pool.slice(0,qty);
      const op={id:newId(),t:'sell',customer,rate,mode:fresh?'Fresh':mix?'Mix':'Normal',freshN:F,date:Date.now(),uids,n:nextN(),ty:sl.ty,ge:sl.ge,dp:sl.dp,pg:sl.pg,fa:sl.fa,fk:sl.fk};
      Q.push(op); saveQueue(); applyOp(op); return op;
    }
    function localAdd(text,cat,fields,pass,flags,allowBad,sup,used){
      const ent=parseEntries(text,fields).map(([u,p,a,c])=>[u,p||pass||'',a,c]);
      if(!ent.length)return{ok:false,error:'No UIDs found'};
      const code=/^[EMHX][MFX]$/.test(cat)?cat:'XX', bf=String(flags||'').replace(/[^DP]/g,''), pws={}, xs={}, fresh=[], moved=[], sk={stock:0,sold:0,bad:0};
      if(used){const pw2={},xs2={},all2=[];ent.forEach(([u,p,a,c])=>{all2.push(u);if(p){pw2[u]=p;UP[u]=p}if(a||c)xs2[u]=[a,c];const f2=bf+(a?'A':'')+(c?'K':'');let t=UF[u]||'';for(const ch of f2)if(t.indexOf(ch)<0)t+=ch;if(t)UF[u]=t});Object.assign(XC,xs2);
      const op2={id:newId(),t:'add',used:true,uids:all2,date:Date.now(),cat:code,pws:pw2,xs:xs2,flags:bf,bad:!!allowBad,sup:String(sup||'').trim().slice(0,40)};Q.push(op2);saveQueue();
      return{ok:true,added:all2.length,moved:0,duplicates:0,skip:{stock:0,sold:0,bad:0},uids:all2,opId:op2.id}}
    const badSet=new Set((DB.bad||[]).map(x=>x[0]));
    ent.forEach(([u,p,a,c])=>{
        const f=bf+(a?'A':'')+(c?'K':'');
        if(DB.sold[u]){sk.sold++;return}
        if(DB.set.has(u)){
          const chg=f.split('').some(ch=>flOf(u).indexOf(ch)<0);
          if((code!=='XX'&&catOf(u)!==code)||(p&&DB.pw[u]!==p)||chg||a||c){moved.push(u);if(p)pws[u]=p;if(a||c)xs[u]=[a,c]}else sk.stock++;
          return;
        }
        if(badSet.has(u)&&!allowBad){sk.bad++;return}
        fresh.push(u);if(p)pws[u]=p;if(a||c)xs[u]=[a,c];
      });
      const all=fresh.concat(moved);
      if(all.length){Object.assign(XC,xs);const op={id:newId(),t:'add',uids:all,date:Date.now(),cat:code,pws,xs,flags:bf,bad:!!allowBad,sup:String(sup||'').trim().slice(0,40)};Q.push(op);saveQueue();applyOp(op)}
      return{ok:true,added:fresh.length,moved:moved.length,duplicates:sk.stock+sk.sold+sk.bad,skip:sk,uids:all};
    }
    async function call(req){
      const a=req.action;
      if(a==='login'){
        const saved=localStorage.getItem('uvp');
        if(SNAP&&saved!==null&&PIN===saved&&localStorage.getItem('uv')===PIN){ // auto sign-in: open instantly, sync in background
          sync().then(()=>{if(!$('app').classList.contains('hidden'))renderStats(stats())});
          return{ok:true,stats:stats()};
        }
        const r=await sync();
        if(r.err)return{ok:false,error:r.err};
        if(r.net){
          if(!SNAP||saved===null)return{ok:false,error:'Connect to the internet for the first login'+(LASTERR?' ('+LASTERR+')':'')};
          if(PIN!==saved)return{ok:false,error:'Wrong PIN'};
        }else{try{localStorage.setItem('uvp',PIN)}catch(e){}}
        return{ok:true,stats:stats()};
      }
      if(a==='stats')return{ok:true,stats:stats()};
      if(a==='sell'){
        const op=localSell(req); if(op.ok===false)return op;
        await sync();
        const r=RES[op.id];
        if(r&&!r.ok)return{ok:false,error:r.error};
        return{ok:true,uids:(r&&r.uids)||op.uids,order:r?r.order:'pending',amount:op.rate*op.uids.length,stats:stats()};
      }
      if(a==='add'){const r=localAdd(req.text,req.cat,req.fields,req.pass,req.flags,req.bad,req.supplier,req.used); if(!r.ok)return r; await sync(); if(r.opId&&RES[r.opId]&&RES[r.opId].ok){const s=RES[r.opId];['added','moved','duplicates','skip','ustats'].forEach(k=>{if(s[k]!==undefined)r[k]=s[k]})} r.stats=stats(); return r}
      if(a==='history'){
        const from=req.from?new Date(req.from+'T00:00:00').getTime():0, to=req.to?new Date(req.to+'T23:59:59').getTime():Infinity, cu=String(req.customer||'').toLowerCase();
        return{ok:true,history:DB.sales.slice().reverse().filter(x=>x.date>=from&&x.date<=to&&(!cu||String(x.customer).toLowerCase().indexOf(cu)>=0)).slice(0,200)
          .map(x=>({order:x.order,ts:x.date,date:fmtD(x.date,1),customer:x.customer,qty:x.qty,rate:x.rate,amount:x.amount,uids:x.uids,mode:x.mode,status:x.status}))};
      }
      if(a==='customers'&&(!req.src||req.src==='main')){
        const m={};
        const mr=req.month?monthRange(req.month):null;DB.sales.forEach(x=>{if(x.status==='Undone')return;if(mr&&(x.date<mr[0]||x.date>=mr[1]))return;const c=m[x.customer]=m[x.customer]||{name:x.customer,orders:0,qty:0,amount:0,last:0};c.orders++;c.qty+=Number(x.qty)||0;c.amount+=Number(x.amount)||0;c.last=Math.max(c.last,x.date)});
        return{ok:true,list:Object.keys(m).map(k=>m[k]).sort((p,q)=>q.amount-p.amount||q.qty-p.qty).map(c=>(c.last=fmtD(c.last),c))};
      }
      if(a==='find'){
        const u=String(req.uid||'').trim(); if(!u)return{ok:false,error:'Enter a UID'};
        const s=DB.sold[u]; if(s)return{ok:true,where:'sold',customer:s.customer,date:fmtD(s.date,1),order:s.order};
        if(DB.set.has(u))return{ok:true,where:'stock'};
        const b=DB.bad.find(x=>x[0]===u); if(b)return{ok:true,where:'bad',customer:b[1],order:b[2]};
        try{const r2=await net({action:'find',uid:u});if(r2&&r2.ok&&r2.where!=='none')return r2}catch(e){}
      return{ok:true,where:'none'};
      }
      // undo, replace, change PIN: these need internet
      try{
        const sy=await sync();
        if(sy.net)return{ok:false,error:'This needs an internet connection'};
        if(Q.length)return{ok:false,error:'Waiting to sync. Try again in a moment'};
        const r=await net(req);
        if(r.ok){
          if(r.x)Object.assign(XC,r.x);
          if(a==='changepin'){PIN=req.newPin;try{localStorage.setItem('uvp',PIN)}catch(e){}}
          await sync(); r.stats=stats();
        }
        return r;
      }catch(e){return{ok:false,error:'This needs an internet connection'}}
    }
    SNAP=LS.get('uvs_'+activeConn().id)||LS.get('uvs'); Q=LS.get('uvq_'+activeConn().id); if(!Array.isArray(Q))Q=LS.get('uvq')||[]; saveQueue(); rebuild();
    window.addEventListener('online',()=>{
      ONLINE=false;
      toast('Internet connected — syncing saved changes');
      setTimeout(()=>sync().then(()=>{if(!$('app').classList.contains('hidden'))renderStats(stats())}),500);
    });
    window.addEventListener('offline',()=>{
      ONLINE=false;
      if(!$('app').classList.contains('hidden')) renderStats(stats());
      toast('Offline mode — changes are saved on this device');
    });

    const esc = v => String(v).replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
    const money = n => Number(n || 0).toLocaleString();
    const PG = {sell:['Sell','Give IDs to a customer'], orders:['Orders','History, export and undo'], cust:['Customers','Your top buyers'],
      find:['UID search','Find where any UID went'], add:['Add New Stock','Load fresh IDs'], sec:['Settings','Security, Google Sheet, backup and updates'], ret:['Returns & Replace','Take IDs back or replace bad ones'], used:['Used IDs','Sell and add used stock separately'], money:['Money','Udhaar, profit, suppliers and rates'], chk:['UID checker','Find which UIDs are live or dead']};

    function toast(m){const t=$('toast');t.textContent=m;t.classList.add('show');setTimeout(()=>t.classList.remove('show'),1800)}
    function toggleMenu(f){const a=$('app');a.classList.toggle('menu-open',f===undefined?!a.classList.contains('menu-open'):f)}
    document.addEventListener('keydown',e=>{if(e.key==='Escape')toggleMenu(false)});
    function lockApp(){
      toggleMenu(false);
      try{localStorage.removeItem('uv');localStorage.removeItem('uvt')}catch(e){}
      PIN=''; LAST=[]; ROWS=[];
      ['pin','cust','qty','rate','addTxt','addPass','retTxt','curP','newP','cnfP','fUid'].forEach(i=>{const e=$(i); if(e)e.value='';});
      ['fRes','retRes'].forEach(i=>$(i).classList.add('hidden')); hideModals(); LASTIDS=[]; $('lastBtn').classList.add('hidden');
      $('loginErr').textContent=''; $('loginBtn').disabled=false;
      const p=$('pin'); p.type='password'; p.nextElementSibling.innerHTML=ic('eye');
      showTab('sell'); setMode('normal'); updTot(); cnt();
      $('app').classList.add('hidden'); $('login').classList.remove('hidden');
      setTimeout(()=>p.focus(),50);
    }
    function setQty(n){$('qty').value=n<0?availN(SEL):n; updTot()}
    function updTot(){
      const q=Number($('qty').value),r=Number($('rate').value);$('tot').textContent=(q&&r)?'Total '+money(q*r):'';
      const el=$('sumLine');if(!el)return;const av=availN(SEL);
      document.querySelectorAll('.chips .chip[data-q]').forEach(b=>b.classList.toggle('on',Number(b.dataset.q)===q));
      el.className='sumline'+(q>av?' bad':'');
      el.textContent=q?(q>av?'Only '+money(av)+' available in this selection':money(q)+' IDs \u00b7 '+selFull(SEL).split(', ').join(' \u00b7 ')+' \u00b7 '+(MODE==='fresh'?'Fresh':MODE==='mix'?'Mix':'Oldest first')):'';
    }
    function setMode(m){MODE=m; document.querySelectorAll('#seg button').forEach(b=>b.classList.toggle('on',b.dataset.m===m)); try{updTot()}catch(e){}}
    function eye(b){const i=b.previousElementSibling, show=i.type==='password'; i.type=show?'text':'password'; b.innerHTML=ic(show?'eyeoff':'eye')}
    const ADDS={p:false,a:false,c:false};   // what every pasted line contains, in this order: UID|password|2FA|cookies
    const segSet=(id,v)=>document.querySelectorAll('#'+id+' button').forEach(b=>b.classList.toggle('on',b.dataset.v===v));
    const addFields=()=>{const f=[];if(ADDS.p)f.push('p');if(ADDS.a)f.push('a');if(ADDS.c)f.push('c');return f};
    function drawFields(){
      const nm={p:'password',a:'2FA key',c:'cookies'}, f=addFields(), fmt2=['UID'].concat(f.map(k=>nm[k])).join('|');
      $('addFields').innerHTML=[['p','Password'],['a','2FA key'],['c','Cookies']].map(x=>'<button type="button" class="opt'+(ADDS[x[0]]?' on':'')+'" role="checkbox" aria-checked="'+ADDS[x[0]]+'" onclick="togF(\''+x[0]+'\')">'+x[1]+'</button>').join('');
      $('fmtBox').innerHTML=f.length?'Each line: <b>'+fmt2+'</b>'+(f.length>1?' (leave a field empty to skip it)':''):'One UID per line. Tick what each line also has after the UID.';
      $('pwSame').classList.toggle('hidden',ADDS.p);
      $('addTxt').placeholder=f.length?fmt2+', one per line':'Paste one UID per line';
    }
    function togF(k){ADDS[k]=!ADDS[k];drawFields();cnt()}
    function clearIds(){$('addTxt').value='';cnt()}
    async function pasteIds(){
      try{const t=await navigator.clipboard.readText();if(t){$('addTxt').value=t;cnt();return}}catch(e){}
      toast('Long-press the box and choose Paste'); $('addTxt').focus();
    }
    function cnt(){
      const ent=parseEntries($('addTxt').value,addFields()), allowBad=$('addBad').checked;
      const badSet=new Set(((DB&&DB.bad)||[]).map(x=>x[0]));
      let nw=0,st=0,so=0,bd=0;
      if(ADDU)nw=ent.length;else if(DB)ent.forEach(([u])=>{if(DB.sold[u])so++;else if(DB.set.has(u))st++;else if(badSet.has(u)&&!allowBad)bd++;else nw++});
      const c=[];
      if(!ent.length)c.push('<span class="ac">Paste UIDs above</span>');
      else{
        c.push('<span class="ac ok">'+money(nw)+' new</span>');
        if(st)c.push('<span class="ac warn">'+money(st)+' already in stock</span>');
        if(so)c.push('<span class="ac warn">'+money(so)+' already sold</span>');
        if(bd)c.push('<span class="ac warn">'+money(bd)+' marked Bad</span>');
        const nOf=i=>ent.filter(e=>e[i]).length, chip=(n,t)=>'<span class="ac '+(n===ent.length?'ok':'warn')+'">'+money(n)+' with '+t+'</span>';
        if(ADDS.p){const dp=new Set(ent.filter(e=>e[1]).map(e=>e[1]));c.push(chip(nOf(1),'password'+(dp.size>1?' ('+dp.size+' different)':'')))}
        else if($('addPass').value.trim())c.push('<span class="ac ok">same password on all</span>');
        if(ADDS.a)c.push(chip(nOf(2),'2FA'));
        if(ADDS.c)c.push(chip(nOf(3),'cookies'));
        c.push('<span class="ac '+(ADDF.dp?'ok':'')+'">'+(ADDF.dp?'With DP':'Without DP')+'</span>');if(ADDF.pg)c.push('<span class="ac ok">Page created</span>');
        {const txt=$('addTxt').value,raw=addFields().length?txt.split(/\r?\n/).filter(l=>l.trim()).length:txt.split(/[\s,;]+/).filter(Boolean).length,dupl=raw-ent.length,odd=ent.filter(e=>!/^\d{6,25}$/.test(e[0])).length;
          if(dupl>0)c.push('<span class="ac warn">'+money(dupl)+' repeated in the paste (ignored)</span>');
          if(odd>0)c.push('<span class="ac warn">'+money(odd)+' UID'+(odd===1?'':'s')+' not plain numbers, check them</span>')}
        c.push('<span class="ac">to the bottom, in pasted order</span>');
      }
      $('addChips').innerHTML=c.join('');
      {const pv=$('addPv'),e0=ent[0];if(pv){if(e0&&addFields().length){pv.classList.remove('hidden');const t=(x,n)=>x?'<b>OK</b> <i>('+x.length+' chars)</i>':'<b class="no">empty</b>';pv.innerHTML='First line: <code>'+esc(e0[0])+'</code>'+(ADDS.p?' &middot; Password '+t(e0[1]):'')+(ADDS.a?' &middot; 2FA '+t(e0[2]):'')+(ADDS.c?' &middot; Cookies '+t(e0[3]):'')}else pv.classList.add('hidden')}}
      $('addBtn').innerHTML=ic('add')+(nw?'Add '+money(nw)+' new ID'+(nw===1?'':'s')+(ADDU?' to Used stock':''):(st?'Update existing IDs':(ADDU?'Add to Used stock':'Add to stock')));
    }

    /* ===== 24h session + wrong-PIN lockout ===== */
    const SESSION_MS=24*60*60*1000;
    const lsSet=(k,v)=>{try{localStorage.setItem(k,v)}catch(e){}};
    const lsDel=k=>{try{localStorage.removeItem(k)}catch(e){}};
    function sessionExpired(){const t=Number(localStorage.getItem('uvt')||0);return !!t&&Date.now()-t>SESSION_MS}
    async function refreshNow(){
      const b=$('rfBtn'); if(b.classList.contains('spin'))return; b.classList.add('spin');
      const r=await sync(); b.classList.remove('spin');
      renderStats(stats());
      const ot=document.querySelector('[data-tab=orders]'); if(ot&&!ot.classList.contains('hidden')&&typeof loadHistory==='function')try{loadHistory()}catch(e){}
      if(r.net)toast('No internet, showing saved data'); else if(!r.err)toast('Updated from sheet');
    }
    function checkSession(){
      if($('app').classList.contains('hidden'))return;
      if(sessionExpired()){lockApp();refreshBio();$('loginErr').textContent='Session expired after 24 hours. Enter your PIN again.'}
    }
    setInterval(checkSession,60000);
    document.addEventListener('visibilitychange',()=>{if(!document.hidden){checkSession();if(!$('app').classList.contains('hidden'))sync().then(()=>renderStats(stats()))}});
    function failPin(){
      let n=Number(localStorage.getItem('uvf')||0)+1;
      if(n>=5){lsSet('uvl',Date.now()+60000);n=0;$('loginErr').textContent='Too many wrong tries. Locked for 1 minute.'}
      lsSet('uvf',n);
    }
    async function logoutBtn(){
      if(Q.length&&!(await ask(Q.length+' sale(s) are still waiting to sync. They stay saved and will sync after you log in again. Logout now?',{title:'Logout now?',ok:'Logout'})))return;
      lockApp(); refreshBio();
    }
    /* ===== Cut / Share / Report / Fingerprint / Smart helpers ===== */
    function shareText(t){
      if(window.Android&&Android.shareText)Android.shareText(t);
      else if(navigator.share)navigator.share({text:t}).catch(()=>{});
      else copyText(t);
    }
    function cutUids(){copyText(LAST.join('\n'));$('uids').textContent='';LAST=[];LASTIDS=[];closeModal();$('lastBtn').classList.add('hidden');toast('Cut: copied and cleared from screen')}
    function shareUids(){shareText(LAST.join('\n'))}
    const shareRow=async i=>{await ensureX(ROWS[i].uids);shareText(lines(ROWS[i].uids))};
    function shareReport(){
      toggleMenu(false); const s=stats();
      shareText('FB IDs Vault report, '+fmtD(Date.now())+'\nSold today: '+money(s.today)+' IDs, earned '+money(s.earnToday)+'\nThis month: '+money(s.month)+' IDs, earned '+money(s.earnMonth)+'\nTotal sold: '+money(s.sold)+' IDs, earned '+money(s.earnAll)+'\nStock left: '+money(s.available)+' of '+money(s.total));
    }
    let AUTO='';
    function fillRate(){
      const n=($('cust').value||'').trim().toLowerCase(); if(!n||!DB)return;
      let best=null; DB.sales.forEach(x=>{if(x.status!=='Undone'&&String(x.customer).trim().toLowerCase()===n&&Number(x.rate)>0&&(!best||Number(x.date)>Number(best.date)))best=x});
      const r=$('rate'); if(best&&r.value===''){r.value=best.rate;AUTO=String(best.rate);updTot()}
    }
    function refreshBio(){
      let ok=false; try{ok=!!(window.Android&&Android.canBio&&Android.canBio()&&localStorage.getItem('uvp')!==null)}catch(e){}
      $('bioBtn').classList.toggle('hidden',!ok); return ok;
    }
    function bioLogin(){ if(window.Android&&Android.bio)Android.bio(); }
    window.onBio=ok=>{ if(!ok)return; $('pin').value=localStorage.getItem('uvp')||''; doLogin({preventDefault(){}}); };
    async function doLogin(e){
      e.preventDefault();
      const wait=Number(localStorage.getItem('uvl')||0)-Date.now();
      if(wait>0){$('loginErr').textContent='Too many wrong tries. Try again in '+Math.ceil(wait/1000)+' sec.';return false}
      PIN=$('pin').value; $('loginBtn').disabled=true; $('loginBtn').textContent='Unlocking...'; $('loginErr').textContent='';
      try{
        const r=await call({action:'login'});
        if(!r.ok){$('loginErr').textContent=r.error; if(/pin/i.test(r.error||''))failPin(); PIN='';}
        else{lsSet('uv',PIN); lsSet('uvt',Date.now()); lsSet('uvf',0); enter(r.stats);}
      }catch(x){$('loginErr').textContent='Error: '+((x&&x.message)||x);}
      $('loginBtn').disabled=false; $('loginBtn').textContent='Unlock'; return false;
    }
    function enter(s){$('login').classList.add('hidden');$('app').classList.remove('hidden');renderStats(s);if(s.low)setTimeout(()=>toast('Low stock: only '+s.available+' IDs left'),700)}
    async function run(req,errId){
      try{const r=await call(req); if(!r.ok){const m=/Unknown action/i.test(r.error||'')?'The sheet script is old. Deploy the latest Code.gs (Manage deployments, Edit, New version).':r.error; errId?($(errId).textContent=m):toast(m); return null;} return r;}
      catch(e){const m='Error: '+((e&&e.message)||e); errId?($(errId).textContent=m):toast(m); return null;}
    }
    function showTab(t){
      toggleMenu(false);
      document.querySelectorAll('[data-tab]').forEach(e=>e.classList.toggle('hidden',e.dataset.tab!==t));
      document.querySelectorAll('#nav button').forEach(b=>b.classList.toggle('on',b.dataset.t===t));
      $('pgT').textContent=PG[t][0]; $('pgS').textContent=PG[t][1]; window.scrollTo(0,0);
      if(t==='orders')loadHistory(); if(t==='cust')loadCust();
    }
    /* ===== Saved customer names ===== */
    let NAMES=[];
    function saveName(n){n=String(n||'').trim();if(!n)return;const l=(LS.get('uvnames')||[]).filter(x=>String(x).toLowerCase()!==n.toLowerCase());l.unshift(n);LS.set('uvnames',l.slice(0,300));_nm=null}
    function allNames(){
      if(_nm)return _nm;
      const seen=new Set(),out=[],add=n=>{n=String(n||'').trim();const k=n.toLowerCase();if(n&&!seen.has(k)){seen.add(k);out.push(n)}};
      if(DB&&DB.sales)DB.sales.slice().sort((a,b)=>(Number(b.date)||0)-(Number(a.date)||0)).forEach(x=>add(x.customer));
      (LS.get('uvnames')||[]).forEach(add); _nm=out; return out;
    }
    function drawNames(){
      const all=allNames(), q=($('cust').value||'').trim().toLowerCase();
      try{fillRate()}catch(x){}
      try{repHint()}catch(x){}
      setH('nchips','');
      const dd=$('nameDd'); if(!dd)return;
      /* show suggestions only after the first letter is typed (and only while the box is focused) */
      if(!q||document.activeElement!==$('cust')){NAMES=[];dd.classList.add('hidden');return}
      const starts=[],has=[];
      all.forEach(n=>{const l=n.toLowerCase();if(l===q)return;if(l.startsWith(q))starts.push(n);else if(l.split(/\s+/).some(w=>w.startsWith(q)))has.push(n)});
      NAMES=starts.concat(has).slice(0,30);
      if(!NAMES.length){dd.classList.add('hidden');return}
      dd.innerHTML=NAMES.map((n,i)=>'<button type="button" class="ddi" role="option" onmousedown="event.preventDefault()" ontouchstart="this.__t=Date.now()" onclick="pickName('+i+')">'+esc(n)+'</button>').join('');
      dd.scrollTop=0; dd.classList.remove('hidden');
    }
    function ago(t){const d=Math.floor((Date.now()-Number(t))/864e5);return d<=0?'today':d===1?'yesterday':d+' days ago'}
    function repHint(){
      const el=$('repHint');if(!el||!DB)return;
      const n=($('cust').value||'').trim().toLowerCase();let best=null;
      if(n)DB.sales.forEach(x=>{if(x.status!=='Undone'&&String(x.customer).trim().toLowerCase()===n&&(!best||Number(x.date)>Number(best.date)))best=x});
      if(!best){el.classList.add('hidden');return}
      el.classList.remove('hidden');
      el.innerHTML='<span>Last order: <b>'+money(best.qty)+' IDs</b>'+(Number(best.rate)?' at <b>'+money(best.rate)+'</b>':'')+', '+ago(best.date)+'</span><button type="button" class="mini" onclick="repeatLast()">Same again</button>';
      el.__q=best.qty;el.__r=best.rate;
    }
    function repeatLast(){const el=$('repHint');if(!el||el.__q==null)return;$('qty').value=el.__q;if(Number(el.__r)){$('rate').value=el.__r;AUTO=String(el.__r)}updTot();try{drawCats()}catch(e){}$('qty').focus()}
    function hideNameDd(){const d=$('nameDd');if(d)setTimeout(()=>d.classList.add('hidden'),120)}
    function pickName(i){$('cust').value=NAMES[i]||'';NAMES=[];$('nameDd').classList.add('hidden');try{fillRate()}catch(x){}try{repHint()}catch(x){}$('qty').focus()}
    function drawCats(){
      const optsHtml=(arr,cur,fn,count)=>arr.map(x=>{const n=count?count(x[0]):null;return '<button type="button" class="opt'+(x[0]===cur?' on':'')+(n===0?' zero':n>0&&n<=10?' low':'')+'" role="radio" aria-checked="'+(x[0]===cur)+'" onclick="'+fn+'(\''+x[0]+'\')">'+x[1]+(n===null?'':'<small>'+money(n)+'</small>')+'</button>'}).join('');
      const put=(id,h)=>{const e=$(id);if(e&&e.innerHTML!==h)e.innerHTML=h};
      const YN=[['','Any'],['y','With'],['n','Without']];
      const CT=calcCounts();
      {
        const W=CT.W,S=CT.S;
        const pick=(arr,f)=>arr.filter(x=>x[0]===''||x[0]===SEL[f]||(W[f][x[0]]||0)>0);   // only what exists in the whole stock
        const grp=(gp,id,arr,f,fn,show)=>{const g=$(gp);if(g)g.classList.toggle('hidden',!(show||SEL[f]));put(id,optsHtml(pick(arr,f),SEL[f],fn,k=>S[f][k]||0))};
        const ty=[['','Any']].concat(TYPES), ge=[['','Any']].concat(GENS);
        grp('gpTy','selTyS',ty,'ty','selTy',pick(ty,'ty').length>2);
        grp('gpGe','selGeS',ge,'ge','selGe',pick(ge,'ge').length>2);
        grp('gpDp','selDpS',[['','All'],['y','With DP'],['n','Without DP']],'dp','selDp',(W.dp.y||0)>0&&(W.dp.n||0)>0);   // only when you really have both kinds
        grp('gpPg','selPgS',YN,'pg','selPg',(W.pg.y||0)>0);
        grp('gpFa','selFaS',YN,'fa','selFa',(W.fa.y||0)>0);
        grp('gpFk','selFkS',YN,'fk','selFk',(W.fk.y||0)>0);
      }
      put('addToS',[[false,'Main stock'],[true,'Used stock']].map(x=>'<button type="button" class="opt'+(!!ADDU===x[0]?' on':'')+'" role="radio" aria-checked="'+(!!ADDU===x[0])+'" onclick="setAddTo('+x[0]+')">'+x[1]+'</button>').join(''));
    put('addTyS',optsHtml([TYPES[3]].concat(TYPES.slice(0,3)),ADDC.ty,'addTy'));
      put('addGeS',optsHtml([GENS[2]].concat(GENS.slice(0,2)),ADDC.ge,'addGe'));
      put('addDpS',[[false,'Without DP'],[true,'With DP']].map(x=>'<button type="button" class="opt'+(!!ADDF.dp===x[0]?' on':'')+'" role="radio" aria-checked="'+(!!ADDF.dp===x[0])+'" onclick="setAddDp('+x[0]+')">'+x[1]+'</button>').join(''));
      put('addFlagS',[['pg','Page already created']].map(x=>'<button type="button" class="opt'+(ADDF[x[0]]?' on':'')+'" role="checkbox" aria-checked="'+!!ADDF[x[0]]+'" onclick="togAddF(\''+x[0]+'\')">'+x[1]+'</button>').join(''));
      {const fc={D:0,P:0,A:0,K:0};DB.stock.forEach(u=>{const f=flOf(u);for(const k in fc)if(f.indexOf(k)>=0)fc[k]++});const fi=$('flagInfo');if(fi)fi.textContent='With DP: '+money(fc.D)+' \u00b7 Page created: '+money(fc.P)+' \u00b7 2FA: '+money(fc.A)+' \u00b7 Cookies: '+money(fc.K)}
      $('addInfo').textContent=(ADDU?'Used \u00b7 ':'')+catName(ADDC.ty,ADDC.ge).replace(', ',' \u00b7 ')+(ADDF.dp?' \u00b7 With DP':' \u00b7 Without DP')+(ADDF.pg?' \u00b7 Page':'');
      $('addWarn').classList.toggle('hidden',!TAGS_OLD); try{cnt()}catch(e){}
      $('selInfo').textContent=money(CT.sel)+' IDs available'+(selActive(SEL)?' in this selection':''); try{updTot()}catch(e){}
      {
        const cD={},cN={};let nD=0,nN=0;
        DB.stock.forEach(u=>{const c=catOf(u);if(flOf(u).indexOf('D')>=0){cD[c]=(cD[c]||0)+1;nD++}else{cN[c]=(cN[c]||0)+1;nN++}});
        const grid=c=>'<table class="cgrid"><tr><th></th>'+GENS.map(g=>'<th>'+g[1]+'</th>').join('')+'<th>Total</th></tr>'+TYPES.map(t=>'<tr><td>'+t[1]+'</td>'+GENS.map(g=>{const n=c[t[0]+g[0]]||0;return'<td class="'+(n?'':'z')+'">'+n+'</td>'}).join('')+'<td><b>'+cc(c,t[0],'')+'</b></td></tr>').join('')
          +'<tr><td>All</td>'+GENS.map(g=>'<td><b>'+cc(c,'',g[0])+'</b></td>').join('')+'<td><b>'+cc(c,'','')+'</b></td></tr></table>';
        $('cgrid').innerHTML=nD?'<div class="cgh dp">With DP <span>'+money(nD)+'</span></div>'+grid(cD)+'<div class="cgh">Without DP <span>'+money(nN)+'</span></div>'+grid(cN):grid(cN);
      }
    }
    const selTy=k=>{SEL.ty=k;drawCats()}, selGe=k=>{SEL.ge=k;drawCats()}, selDp=k=>{SEL.dp=k;drawCats()}, selPg=k=>{SEL.pg=k;drawCats()}, selFa=k=>{SEL.fa=k;drawCats()}, selFk=k=>{SEL.fk=k;drawCats()}, addTy=k=>{ADDC.ty=k;drawCats()}, addGe=k=>{ADDC.ge=k;drawCats()};
    function renderStats(s){
      $('verWarn').classList.toggle('hidden',!s.online||SCRIPT_VER>=APP_VER);$('pinWarn').classList.toggle('hidden',!s.defPin);$('app').classList.toggle('staff',s.role==='staff');
      $('verInfo').textContent='Found: '+(SCRIPT_VER?'script version '+SCRIPT_VER:'no version number')+', needed: '+APP_VER+'. Connected through: '+(netMode()==='page'?'this web page':'the link '+shortUrl(APP_URL))+'.';
      const set=(i,v)=>$(i).textContent=money(v);
      set('sAv',s.available);set('sSold',s.sold);set('sTot',s.total);set('sToday',s.today);set('sMonth',s.month);
      set('eToday',s.earnToday);set('eMonth',s.earnMonth);set('eAll',s.earnAll);set('sbAv',s.available);
      const pc=s.total?Math.round(s.available/s.total*100):0;
      ['meter','meter2'].forEach(i=>{$(i).classList.toggle('low',s.low);$(i).firstElementChild.style.width=pc+'%'});
      $('kMain').classList.toggle('low',s.low); $('heroBar').style.width=pc+'%'; $('gauge').style.setProperty('--pc',pc); $('gaugePc').textContent=pc+'%'; try{drawNames()}catch(e){} try{drawCats()}catch(e){}
      $('stTxt').textContent=money(s.available)+' of '+money(s.total)+' IDs left ('+pc+'%)';
      const p=$('pill'); p.textContent=(s.online?'':'Offline, ')+(s.pending?s.pending+' waiting to sync, ':'')+(s.low?'Low stock: '+s.available+' left':s.available+' IDs ready'); p.classList.toggle('low',s.low||!s.online);
      const mx=Math.max.apply(null,s.last7.map(x=>x.n).concat(1));
      setH('chart',s.last7.map(x=>'<div class="bar"><em>'+x.n+'</em><i style="height:'+Math.round(x.n/mx*110)+'px"></i>'+x.l+'</div>').join(''));
    }
    async function sell(){
      const c0=$('cust').value.trim().toLowerCase(), q0=Number($('qty').value);
      if(c0&&q0&&DB&&DB.sales.some(x=>x.status!=='Undone'&&String(x.customer).trim().toLowerCase()===c0&&Number(x.qty)===q0&&Date.now()-Number(x.date)<120000)&&!(await ask('The same order ('+q0+' IDs) was just given to this customer. Give again?',{title:'Same order again?',ok:'Give again'})))return;
      $('sellErr').textContent=''; $('sellBtn').disabled=true; $('sellBtn').classList.add('loading'); $('sellBtn').innerHTML='<span class="bspin"></span><span>Getting your IDs…</span>';
      const customer=$('cust').value.trim();
      const r=await run({action:'sell',customer,qty:$('qty').value,rate:$('rate').value,mode:MODE,freshN:($('mixN')||{}).value,ty:SEL.ty,ge:SEL.ge,dp:SEL.dp,pg:SEL.pg,fa:SEL.fa,fk:SEL.fk},'sellErr');
      if(r){
        LAST=r.uids.map(fmt); LASTNAME=customer; saveName(customer);
        $('resTitle').textContent=r.uids.length+' IDs for '+customer+(selActive(SEL)?' ['+selFull(SEL)+']':'')+(r.amount?' ('+money(r.amount)+')':'')+(typeof r.order==='number'?', Order #'+r.order:', waiting to sync');
        LASTIDS=r.uids.slice(); LASTMISS=r.uids.filter(u=>!(DB.pw&&DB.pw[u]));
        $('pwBar').classList.toggle('hidden',!LASTMISS.length); $('pwFix').value='';
        if(LASTMISS.length){
          $('resTitle').textContent+=' | '+LASTMISS.length+' IDs have no password';
          $('pwBarNote').textContent=PW_OLD?'The sheet script is old, so passwords cannot be read. Deploy the latest Code.gs (Manage deployments, Edit, New version).':LASTMISS.length+' of these IDs have no password saved in the sheet. Type one below to save it on them.';
          $('pwFixRow').classList.toggle('hidden',PW_OLD); toast(LASTMISS.length+' IDs have no password');
        }
        $('uids').textContent=LAST.join('\n');
        drawResPw(); drawResMeta(customer,r); showModal('resModal'); $('lastBtn').classList.remove('hidden');
        renderStats(r.stats); $('cust').value=''; $('qty').value=''; updTot();   // the rate stays until you change it
        drawNames(); if(r.stats.low)toast('Low stock: only '+r.stats.available+' IDs left');
      }
      $('sellBtn').disabled=false; $('sellBtn').classList.remove('loading'); $('sellBtn').textContent='Get IDs';
    }
    async function addStock(){
      $('addErr').textContent='';
      const ty=ADDC.ty||'X', ge=ADDC.ge||'X', code=ty+ge;   // category chosen with the option chips
      ADDC.ty=ty; ADDC.ge=ge;
      const used=!!ADDU, flags=addFlags(), fields=addFields(), pass=!ADDS.p?$('addPass').value.trim():'', hadPass=ADDS.p||!!pass;
      $('addBtn').disabled=true;
      const r=await run({action:'add',used,text:$('addTxt').value,cat:code,fields,pass,flags,bad:$('addBad').checked,supplier:$('addSup').value.trim()},'addErr');
      if(r){
        $('addTxt').value=''; $('addPass').value=''; cnt(); renderStats(r.stats);
        const ids=r.uids||[], pending=Q.length>0, sk=r.skip||{stock:0,sold:0,bad:0};
        const miss=(!pending&&!used&&code!=='XX')?ids.filter(u=>catOf(u)!==code).length:0;
        const L=[];
        L.push('Category: <b>'+esc(catName(ty,ge))+'</b> (Batch in sheet: <b>'+(code==='XX'?'blank':code)+'</b>)');
        L.push('New IDs added: <b>'+money(r.added)+'</b> at the <b>bottom</b> of the '+(used?'<b>Used</b> ':'')+'stock (first pasted = upper, last pasted = freshest)');
        if(flags)L.push('Marked: <b>'+(flags.indexOf('D')>=0?'DP':'')+(flags.length>1?' + ':'')+(flags.indexOf('P')>=0?'Page created':'')+'</b>');
        {const n2=ids.filter(u=>flOf(u).indexOf('A')>=0).length,nk=ids.filter(u=>flOf(u).indexOf('K')>=0).length;if(n2)L.push('2FA saved on <b>'+money(n2)+'</b> IDs');if(nk)L.push('Cookies saved on <b>'+money(nk)+'</b> IDs')}
        if(r.moved)L.push('Category / password updated on IDs already in stock: <b>'+money(r.moved)+'</b>');
        if(sk.stock)L.push('Skipped, already in stock: <b>'+money(sk.stock)+'</b>');
        if(sk.sold)L.push('Skipped, already sold: <b>'+money(sk.sold)+'</b> (use the Returns tab to take them back)');
        if(sk.bad)L.push('Skipped, marked Bad: <b>'+money(sk.bad)+'</b> (tick "re-add Bad IDs" to add them)');
        if(!used)L.push('Now in this category: <b>'+money(CATS[code]||0)+'</b> IDs');
        L.push(used?'Used stock now: <b>'+money(r.ustats?r.ustats.available:0)+'</b> IDs':'Total stock: <b>'+money(r.stats.available)+'</b> IDs');
        const wp=used?[]:ids.filter(u=>pwOf(u)), dp=new Set(wp.map(pwOf));
        if(wp.length)L.push('Passwords saved on <b>'+money(wp.length)+'</b> IDs ('+dp.size+' different)');
        else if(hadPass&&!pending&&!used)L.push('<span style="color:var(--warn)">No passwords were saved.</span>');
        if(pending)L.push('<span style="color:var(--warn)">No internet. The IDs will reach the sheet after the next sync.</span>');
        if(miss)L.push('<span style="color:var(--bad)"><b>Warning:</b> the category of '+miss+' IDs was not saved in the sheet. Deploy the latest Code.gs (Manage deployments, Edit, New version).</span>');
        const pmiss=(!pending&&!ADDS.p&&pass&&!used)?ids.filter(u=>!(DB.pw&&DB.pw[u])).length:0;
        if(pmiss)L.push('<span style="color:var(--bad)"><b>Warning:</b> the password of '+pmiss+' IDs was not saved in the sheet. Deploy the latest Code.gs (Manage deployments, Edit, New version).</span>');
        $('amT').textContent=(r.added||r.moved)?(used?'Used stock added':'Stock added'):'No new IDs were added';
        $('amBody').innerHTML=L.join('<br>');
        showModal('addModal');
      }
      $('addBtn').disabled=false;
    }
    async function changePin(){
      const n=$('newP').value; $('pinErr').textContent='';
      if(!/^\d{4,10}$/.test(n)){$('pinErr').textContent='New PIN must be 4 to 10 digits';return}
      if(n!==$('cnfP').value){$('pinErr').textContent='PINs do not match';return}
      $('pinBtn').disabled=true;
      const r=await run({action:'changepin',cur:$('curP').value,newPin:n},'pinErr');
      $('pinBtn').disabled=false;
      if(r){PIN=n; try{localStorage.setItem('uv',n)}catch(e){} ['curP','newP','cnfP'].forEach(i=>{$(i).value='';const b=$(i).nextElementSibling;$(i).type='password';if(b)b.innerHTML=ic('eye')}); showModal('pinModal');}
    }
    async function loadHistory(){
      $('hist').innerHTML='<div class="skel"></div><div class="skel"></div><div class="skel"></div>';
      const r=await run({action:'history',from:$('fFrom').value,to:$('fTo').value,customer:$('fCust').value}); if(!r)return;
      ROWS=r.history; const box=$('hist');
      {const ok=ROWS.filter(h=>h.status!=='Undone');let q=0,a=0;ok.forEach(h=>{q+=Number(h.qty)||0;a+=Number(h.amount)||0});$('ordSum').textContent=ok.length?money(ok.length)+' orders, '+money(q)+' IDs'+(a?', earned '+money(a):''):''}
      if(!ROWS.length){box.innerHTML='<div class="empty">No orders found.</div>';return;}
      box.innerHTML=ROWS.map((h,i)=>'<div class="h-item'+(h.status==='Undone'?' undone':'')+'"><div class="who clk" onclick="openOrderRow('+i+')"><b>'+esc(h.customer)+' '+modeTag(h.mode)+dpTag(h.uids)+'</b><span>Order #'+h.order+', '+esc(h.date)+(h.amount?', '+money(h.amount):'')+(h.status==='Undone'?', undone':h.status==='Pending'?', waiting to sync':'')+'</span></div><span class="qty">'+h.qty+'</span><button class="btn sm" onclick="openOrderRow('+i+')">'+ic('eye')+'View</button><button class="btn sm ghost" onclick="copyRow('+i+')">'+ic('copy')+'Copy</button><button class="btn sm ghost" onclick="saveRow('+i+')">'+ic('down')+'.txt</button><button class="btn sm ghost" onclick="shareRow('+i+')">'+ic('share')+'Share</button><button class="btn sm ghost" onclick="waRow('+i+')">'+ic('share')+'WhatsApp</button>'+(h.status==='Undone'||h.status==='Pending'?'':'<button class="btn sm ghost" onclick="undo('+h.order+')">'+ic('undo')+'Undo</button>')+'</div>').join('');
    }
    function dpTag(u){const n=u.filter(x=>flOf(x).indexOf('D')>=0).length;return n?'<span class="tag dpt">'+(n===u.length?'DP':'DP '+n+'/'+u.length)+'</span>':''}
    function ordRange(k){
      const d2=d=>d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0'), t=new Date(), y=new Date(t);y.setDate(y.getDate()-1);
      let f='',to='';
      if(k==='today'){f=to=d2(t)}else if(k==='yday'){f=to=d2(y)}else if(k==='week'){const w=new Date(t);w.setDate(w.getDate()-6);f=d2(w);to=d2(t)}else if(k==='month'){f=d2(new Date(t.getFullYear(),t.getMonth(),1));to=d2(t)}
      $('fFrom').value=f;$('fTo').value=to;$('fCust').value=k==='all'?'':$('fCust').value;loadHistory();
    }
    const copyRow=async i=>{await ensureX(ROWS[i].uids);copyText(lines(ROWS[i].uids))};
    const saveRow=async i=>{await ensureX(ROWS[i].uids);saveTxt(lines(ROWS[i].uids),ROWS[i].customer+'_order'+ROWS[i].order)};
    async function undo(o,fromModal){
      if(!(await ask('Undo order #'+o+'? Its IDs will go back to stock.',{title:'Undo order?',ok:'Undo order',danger:true})))return;
      const r=await run({action:'undo',order:o}); if(r){toast('Order #'+o+' undone'); renderStats(r.stats); if(fromModal)closeModal(); loadHistory(); if(!$('fRes').classList.contains('hidden')&&$('fUid').value.trim())findUid();}
    }
    async function loadCust(){
      $('custList').innerHTML='<div class="skel"></div><div class="skel"></div><div class="skel"></div>';
      const r=await run({action:'customers',month:($('cMonth')||{}).value||'',src:CSRC}); if(!r){$('custList').innerHTML='<div class="empty">Could not load customers.</div>';return} CUSTL=r.list; drawCust();
    }
    let CUSTL=[];
    function drawCust(){
      const q=($('custQ').value||'').trim().toLowerCase(), box=$('custList'), list=CUSTL.filter(c=>!q||String(c.name).toLowerCase().includes(q)); const r={list};
      if(!r.list.length){box.innerHTML='<div class="empty">'+(CUSTL.length?'No customer matches.':'No customers yet.')+'</div>';return;}
      box.innerHTML=r.list.map(c=>'<div class="h-item"><div class="who"><b>'+esc(c.name)+'</b><span>'+c.orders+' orders, last '+esc(c.last)+(c.amount?', '+money(c.amount):'')+'</span></div><span class="qty">'+money(c.qty)+' IDs</span><button class="btn sm ghost" data-n="'+esc(c.name)+'" onclick="custOrders(this.dataset.n)">'+ic('orders')+'Orders</button></div>').join('');
    }
    function custOrders(n){$('fCust').value=n; showTab('orders');}
    let FS=null;
    async function findUid(){
      const uid=$('fUid').value.trim(), box=$('fRes'); const r=await run({action:'find',uid}); if(!r)return;
      FS=null; let h='';
      if(r.where==='sold'){
        const sale=DB.sold[uid]; FS={sale,uid}; const o=saleRow(sale), pend=o.status==='Pending';
        h='<div class="fhead"><span class="tag ok">Sold'+(pend?', waiting to sync':'')+'</span><code>'+esc(uid)+'</code></div>'
         +'<div class="kv">'+kv('Given to',esc(o.customer))+kv('Date &amp; time',esc(o.date))+kv('Order #',esc(o.order))+kv('Password',esc(DB.pw[uid]||'none'))+kv('Order size',money(o.qty)+' IDs')+kv('Rate per ID',money(o.rate))+kv('Order total',money(o.amount))+'</div>'
         +'<div class="facts"><button class="btn sm" onclick="viewFound()">'+ic('orders')+'View full order ('+money(o.qty)+' IDs)</button><button class="btn sm ghost" onclick="replaceUid()">'+ic('swap')+'Replace this ID</button></div>';
      }else if(r.where==='stock'){
        h='<div class="fhead"><span class="tag ok">In stock</span><code>'+esc(uid)+'</code></div>This ID is available and has not been given to any customer.<br>Password: <b>'+esc(DB.pw[uid]||'none')+'</b>';
      }else if(r.where==='bad'){
        const sale=DB.sales.find(x=>String(x.order)===String(r.order)); if(sale)FS={sale,uid};
        h='<div class="fhead"><span class="tag">Marked bad</span><code>'+esc(uid)+'</code></div>'
         +'<div class="kv">'+kv('Was given to',esc(r.customer))+kv('Order #',esc(r.order))+(sale?kv('Date &amp; time',esc(fmtD(sale.date,1))):'')+'</div>'
         +(sale?'<div class="facts"><button class="btn sm" onclick="viewFound()">'+ic('orders')+'View full order</button></div>':'');
      }else h='UID not found in this sheet.';
      box.innerHTML=h; box.classList.remove('hidden');
    }
    function viewFound(){ if(FS)openOrder(saleRow(FS.sale),FS.uid); }
    async function replaceUid(){
      const uid=$('fUid').value.trim();
      if(!(await ask('Mark this ID as bad and give the customer a new one?',{title:'Mark as bad?',ok:'Replace ID',danger:true})))return;
      const r=await run({action:'replace',uid}); if(!r)return;
      $('fRes').innerHTML='<b>Replaced</b><br>New ID for '+esc(r.customer)+' (Order #'+r.order+'):<div class="uids" id="newU" style="margin-top:8px">'+esc(fmt(r.newUid))+'</div><br><button class="btn sm" onclick="copyText($(\'newU\').textContent)">'+ic('copy')+'Copy</button>';
      renderStats(r.stats);
    }
    function exportCsv(){
      if(!ROWS.length)return toast('Load orders first');
      const q=v=>'"'+String(v==null?'':v).replace(/"/g,'""')+'"';
      const lines=['Order,Date,Customer,Qty,Rate,Amount,Mode,Status,UIDs'].concat(ROWS.map(h=>[h.order,h.date,h.customer,h.qty,h.rate,h.amount,h.mode,h.status,h.uids.map(fmtLite).join(' ')].map(q).join(',')));
      saveFile('uid-vault-orders.csv','\ufeff'+lines.join('\n'),'text/csv');
    }
    const copied=t=>{const n=String(t).split('\n').filter(Boolean).length;return n>1?'Copied '+n+' lines':'Copied'};
    function copyText(t){
      if(navigator.clipboard && window.isSecureContext){ navigator.clipboard.writeText(t).then(()=>toast(copied(t))).catch(()=>fallback(t)); }
      else fallback(t);
    }
    function fallback(t){const a=document.createElement('textarea');a.value=t;document.body.appendChild(a);a.select();try{document.execCommand('copy');toast(copied(t))}catch(e){toast('Copy failed, select and copy manually')}a.remove()}
    function copyUids(){copyText(LAST.join('\n'))}
    function saveFile(name,text,mime){
      if(window.Android&&Android.saveFile){Android.saveFile(name,text,mime);return}
      const u=URL.createObjectURL(new Blob([text],{type:mime}));
      const a=document.createElement('a');a.href=u;a.download=name;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(u),1000);
    }
    function saveTxt(t,name){saveFile((name||'uids').replace(/[^\w-]+/g,'_')+'.txt',t,'text/plain')}
    function downloadUids(){saveTxt(LAST.join('\n'),LASTNAME)}


    /* ===== Connection check ===== */
    async function checkConn(){
      const o=$('chkOut'); o.textContent='Checking...'; $('chkBtn').disabled=true;
      const via=netMode()==='page'?'this web page (Apps Script)':'the link '+shortUrl(APP_URL);
      try{
        const r=await net({action:'about'});
        if(!r||!r.ok){
          o.innerHTML='Connected through: <b>'+esc(via)+'</b><br><span style="color:var(--bad)">'+(/Unknown action/i.test((r&&r.error)||'')?'This script is OLD (it does not know the latest commands). Paste the latest Code.gs and deploy a New version.':esc((r&&r.error)||'No answer'))+'</span>';
        }else{
          o.innerHTML='Connected through: <b>'+esc(via)+'</b><br>Spreadsheet: <b>'+esc(r.name)+'</b><br>Script version: <b>'+r.ver+'</b> '+(r.ver>=APP_VER?'(up to date)':'(old, needs '+APP_VER+')')+'<br>IDs in stock: <b>'+money(r.stock)+'</b>, rows sold: <b>'+money(r.sold)+'</b>, orders: <b>'+money(r.orders)+'</b>';
        }
      }catch(e){o.innerHTML='Connected through: <b>'+esc(via)+'</b><br><span style="color:var(--bad)">Could not reach the script: '+esc((e&&e.message)||e)+'</span>'}
      $('chkBtn').disabled=false;
    }

    /* ===== Passwords: grouped copy helpers ===== */
    const PWP={};
    const pwOf=u=>(DB&&DB.pw&&DB.pw[u])||UP[u]||'';
    function pwGroups(uids){const m=new Map();uids.forEach(u=>{const p=pwOf(u);if(!m.has(p))m.set(p,[]);m.get(p).push(u)});return Array.from(m,([pw,ids])=>({pw,ids}))}
    const copyIdsOnly=a=>copyText(a.join('\n'));
    function copyPassOnly(a){const g=pwGroups(a).filter(x=>x.pw);copyText(g.length===1&&g[0].ids.length===a.length?g[0].pw:a.map(pwOf).join('\n'))}
    function pwCopy(key,i,w){const g=PWP[key][i];copyText(w==='ids'?g.ids.join('\n'):w==='pw'?g.pw:lines(g.ids))}
    function pwPanelHtml(key,uids){
      const g=pwGroups(uids); PWP[key]=g; const withPw=g.filter(x=>x.pw);
      if(!withPw.length)return '';
      const b=(i,w,t)=>'<button type="button" class="mini" onclick="pwCopy(\''+key+'\','+i+',\''+w+'\')">'+t+'</button>';
      if(g.length===1)return '<div class="pwp"><div class="pwrow"><span>Password for all '+money(uids.length)+' IDs</span><code>'+esc(g[0].pw)+'</code><i class="sp"></i>'+b(0,'pw',ic('copy')+'Copy password')+'</div></div>';
      return '<div class="pwp"><div class="sub" style="margin:0 0 6px">'+withPw.length+' different password'+(withPw.length===1?'':'s')+' in this list. Copy by group:</div>'
        +g.slice(0,10).map((x,i)=>'<div class="pwrow">'+(x.pw?'<code>'+esc(x.pw)+'</code>':'<span>No password</span>')+'<span>'+money(x.ids.length)+' IDs</span><i class="sp"></i>'+b(i,'ids','IDs')+(x.pw?b(i,'pw','Pass')+b(i,'both','Both'):'')+'</div>').join('')
        +(g.length>10?'<div class="sub">+ '+(g.length-10)+' more groups. Use Copy IDs + passwords above.</div>':'')+'</div>';
    }
    function drawResMeta(customer,r){
      const num=typeof r.order==='number';
      $('resMeta').innerHTML=kv('Customer',esc(customer))+kv('Order',num?'#'+r.order:'Waiting to sync')+kv('Quantity',money(r.uids.length)+' IDs')+kv('Total',r.amount?money(r.amount):'-')
        +kv('Which IDs',modeText(MODE,Number(($('mixN')||{}).value)||0))+kv('Category',selActive(SEL)?esc(selFull(SEL)):'Any');
    }
    function drawResPw(){
      const ex=LASTIDS.some(hasX), any=LASTIDS.some(u=>pwOf(u))||ex;
      ['rcIds','rcPw'].forEach(i=>$(i).classList.toggle('hidden',!any));
      $('rcFa').classList.toggle('hidden',!LASTIDS.some(u=>flOf(u).indexOf('A')>=0)); $('rcCk').classList.toggle('hidden',!LASTIDS.some(u=>flOf(u).indexOf('K')>=0));
      $('rcAll').innerHTML=ic('copy')+(any?'Copy all data':'Copy all');
      $('resPw').innerHTML=pwPanelHtml('res',LASTIDS);
    }

    /* ===== Save a password on IDs that have none ===== */
    async function fixPass(){
      const pw=$('pwFix').value.trim(); if(!pw){toast('Type a password first');return}
      $('pwFixBtn').disabled=true;
      const r=await run({action:'setpass',uids:LASTMISS,pass:pw});
      $('pwFixBtn').disabled=false; if(!r)return;
      LAST=LASTIDS.map(fmt); $('uids').textContent=LAST.join('\n');
      LASTMISS=LASTIDS.filter(u=>!(DB.pw&&DB.pw[u]));
      $('pwBar').classList.toggle('hidden',!LASTMISS.length); $('pwFix').value='';
      drawResPw(); renderStats(r.stats); toast('Password saved on '+r.saved+' IDs');
    }

    /* ===== Returns & Replacements ===== */
    let RETM='return', RETNEW=[];
    function parseUidList(text){
      const out=[],seen=new Set();
      String(text||'').split(/\r?\n/).forEach(l=>{l=l.trim();if(!l)return;const parts=/[|\t]/.test(l)?[l.split(/[|\t]/)[0].trim()]:l.split(/[\s,;]+/);parts.forEach(u=>{if(u&&!seen.has(u)){seen.add(u);out.push(u)}})});
      return out;
    }
    function cntRet(){$('retCnt').textContent=parseUidList($('retTxt').value).length+' IDs detected'}
    function setRet(m){
      RETM=m; document.querySelectorAll('#retSeg button').forEach(b=>b.classList.toggle('on',b.dataset.m===m));
      $('retSub').textContent=m==='return'
        ?'A customer gave IDs back? Paste them here. They are removed from the order and go back into stock (Normal orders go to the front, Fresh orders to the end). The order amount is reduced.'
        :'IDs that do not log in? Paste them here. Each one is marked Bad and the customer gets a new ID from the same category (Fresh orders get a Fresh ID). The old ID is saved in the Bad sheet.';
      $('retBtn').innerHTML=ic(m==='return'?'undo':'swap')+(m==='return'?'Return to stock':'Replace IDs');
      $('retRes').classList.add('hidden'); $('retErr').textContent='';
    }
    async function runRet(){
      $('retErr').textContent=''; const ids=parseUidList($('retTxt').value);
      if(!ids.length){$('retErr').textContent='Paste at least one UID';return}
      if(!(await ask(RETM==='return'?'Return '+ids.length+' ID(s) to stock? They will be removed from the customers\' orders.':'Replace '+ids.length+' ID(s)? Each one is marked Bad and a new ID is given.',{title:RETM==='return'?'Return IDs?':'Replace IDs?',ok:RETM==='return'?'Return':'Replace',danger:true})))return;
      $('retBtn').disabled=true;
      const r=await run({action:RETM==='return'?(RETSRC==='used'?'usedreturn':'returns'):(RETSRC==='used'?'usedreplace':'replacemany'),uids:ids},'retErr');
      $('retBtn').disabled=false; if(!r)return;
      if(r.pw)Object.assign(UP,r.pw);if(r.fl)Object.assign(UF,r.fl);renderStats(r.stats); $('retTxt').value=''; cntRet(); if(r.ustats)try{uStatsDraw(r.ustats)}catch(e){}
      const miss=r.missing||[], cut=a=>a.slice(0,5).join(', ')+(a.length>5?' and '+(a.length-5)+' more':'');
      if(RETM==='return'){
        const by={}; (r.done||[]).forEach(x=>{const k=x.customer+' (Order #'+x.order+')';by[k]=(by[k]||0)+1});
        const L=[]; L.push('<b>'+money((r.done||[]).length)+'</b> IDs are back in '+(RETSRC==='used'?'Used ':'')+'stock');
        Object.keys(by).forEach(k=>L.push(esc(k)+': <b>'+by[k]+'</b>'));
        if(miss.length)L.push('<span style="color:var(--warn)">Not found in Sold (never sold, or already returned): <b>'+miss.length+'</b><br>'+esc(cut(miss))+'</span>');
        L.push(RETSRC==='used'&&r.ustats?'Used stock now: <b>'+money(r.ustats.available)+'</b> IDs':'Total stock now: <b>'+money(r.stats.available)+'</b> IDs');
        $('amT').textContent=(r.done||[]).length?'IDs returned to stock':'Nothing was returned';
        $('amBody').innerHTML=L.join('<br>'); showModal('addModal'); $('retRes').classList.add('hidden');
      }else{
        const d=r.done||[]; RETNEW=d.map(x=>fmt(x.nu));
        $('retTitle').textContent=d.length+' ID(s) replaced';
        $('retOut').textContent=d.map(x=>x.old+'  ->  '+fmt(x.nu)+'   ('+x.customer+', #'+x.order+')').join('\n');
        const nt=[]; if(miss.length)nt.push('Not found in Sold: '+cut(miss)+'.'); if((r.noStock||[]).length)nt.push('No stock left for: '+cut(r.noStock)+'.');
        $('retNote').textContent=nt.join(' ');
        $('retRes').classList.toggle('hidden',!d.length&&!nt.length);
        if(!d.length)$('retErr').textContent=nt.join(' ')||'Nothing was replaced';
        else toast(d.length+' replaced. Old IDs saved as Bad.');
      }
    }

    /* ===== Modals ===== */
    function showModal(id){hideModals();$(id).classList.remove('hidden');document.body.style.overflow='hidden';try{history.pushState({m:id},'')}catch(e){}}
    /* themed confirm dialog (replaces the plain browser confirm box) */
    let _dr=null;
    function ask(msg,o){o=o||{};return new Promise(res=>{
      if(_dr)dlgDone(false);_dr=res;
      $('dIc').textContent=o.danger?'!':'?';$('dIc').className='dic'+(o.danger?' bad':'');
      $('dT').textContent=o.title||'Please confirm';$('dM').textContent=msg;
      const y=$('dYes');y.textContent=o.ok||'Yes';y.className='btn'+(o.danger?' dng':'');$('dNo').textContent=o.no||'Cancel';
      $('dlg').classList.remove('hidden');setTimeout(()=>y.focus(),60);
    })}
    function dlgDone(v){const r=_dr;_dr=null;$('dlg').classList.add('hidden');if(r)r(v)}
    window.addEventListener('keydown',e=>{if(e.key==='Escape'&&_dr){dlgDone(false);e.stopImmediatePropagation()}},true);
    function hideModals(){document.querySelectorAll('.modal').forEach(m=>m.classList.add('hidden'));document.body.style.overflow=''}
    function closeModal(){hideModals();try{if(history.state&&history.state.m)history.back()}catch(e){}}
    window.addEventListener('popstate',hideModals);
    document.addEventListener('keydown',e=>{if(e.key==='Escape')closeModal()});

    /* ===== Order detail (click any order, or "View full order" in UID search) ===== */
    const kv=(k,v)=>'<div><span>'+k+'</span><b>'+v+'</b></div>';
    let OD=null;
    function saleRow(x){return{order:x.order,ts:typeof x.date==='number'?x.date:0,date:typeof x.date==='number'?fmtD(x.date,1):x.date,customer:x.customer,qty:(x.uids||[]).length,rate:x.rate,amount:x.amount,uids:x.uids||[],mode:x.mode,status:x.status}}
    const openOrderRow=i=>openOrder(ROWS[i]);
    async function openOrder(o,hl){
      await ensureX(o.uids);
      OD=o; const undone=o.status==='Undone', pend=o.status==='Pending';
      $('odTitle').textContent=o.customer; $('odSub').textContent='Order #'+o.order;
      const t=$('odTag'); t.textContent=undone?'Undone':pend?'Waiting to sync':'Sold'; t.className='tag'+(undone||pend?'':' ok');
      $('odMeta').innerHTML=kv('Given on',esc(o.date))+kv('Quantity',money(o.qty)+' IDs')+kv('Rate per ID',money(o.rate))+kv('Total amount',money(o.amount))
        +kv('Type',modeLabel(o.mode))+kv('Status',undone?'Undone, IDs back in stock':pend?'Waiting to sync':'Completed');
      $('odCount').textContent=money(o.uids.length)+' UIDs in this order';
      {const ex=o.uids.some(hasX), any=o.uids.some(u=>pwOf(u))||ex; ['odIds','odPw'].forEach(i=>$(i).classList.toggle('hidden',!any)); $('odFa').classList.toggle('hidden',!o.uids.some(u=>flOf(u).indexOf('A')>=0)); $('odCk').classList.toggle('hidden',!o.uids.some(u=>flOf(u).indexOf('K')>=0)); $('odAll').innerHTML=ic('copy')+(any?'Copy all data':'Copy all'); $('odPwp').innerHTML=pwPanelHtml('od',o.uids)}
      $('odUids').innerHTML=o.uids.map(u=>u===hl?'<mark id="odHit">'+esc(fmt(u))+'</mark>':esc(fmt(u))).join('\n');
      $('odUndo').classList.toggle('hidden',undone||pend);
      showModal('ordModal'); $('odUids').scrollTop=0;
      const hit=$('odHit'); if(hit)setTimeout(()=>hit.scrollIntoView({block:'center'}),80);
    }

    /* ===== Google Sheet connection manager ===== */
    const shortUrl=u=>String(u).replace(/^https:\/\/script\.google\.com\//,'').replace(/(macros\/s\/[\w-]{6})[\w-]*(\/exec)$/,'$1…$2');
    function drawConnInfo(){
      const c=activeConn();
      ['connNow','connLoginName'].forEach(i=>{const e=$(i); if(e)e.textContent=c.name});
      const u=$('connNowUrl'); if(u)u.textContent=shortUrl(c.url);
    }
    function cmsg(t,ok){const e=$('connMsg'); e.textContent=t; e.className='cmsg'+(ok===true?' ok':ok===false?' bad':'')}
    function openConn(){ $('cName').value=''; $('cUrl').value=''; cmsg(''); renderConn(); showModal('connModal'); }
    function renderConn(){
      const act=activeConn().id;
      $('connList').innerHTML=allConns().map(c=>{
        const on=c.id===act;
        return '<div class="h-item conn'+(on?' act':'')+'"><div class="who"><b>'+esc(c.name)+(on?' <span class="tag ok">Connected</span>':'')+'</b><span>'+esc(shortUrl(c.url))+'</span></div>'
          +(on?'':'<button class="btn sm" data-id="'+esc(c.id)+'" onclick="switchConn(this.dataset.id)">'+ic('link')+'Connect</button>')
          +(c.builtin||on?'':'<button class="btn sm ghost" data-id="'+esc(c.id)+'" onclick="delConn(this.dataset.id)" aria-label="Remove">'+ic('trash')+'</button>')+'</div>';
      }).join('');
    }
    function checkUrl(raw){
      const u=String(raw||'').trim().replace(/\s+/g,'');
      if(!u)return{error:'Paste the Web app link first'};
      if(/docs\.google\.com\/spreadsheets/i.test(u))return{error:'That is the Google Sheet link. You need the Apps Script Web app link that ends with /exec'};
      if(/\/dev(\?.*)?$/.test(u))return{error:'That is a test link (/dev). Use the link from Deploy, New deployment, that ends with /exec'};
      if(!/^https:\/\/script\.google\.com\/(a\/[^\/]+\/)?macros\/s\/[\w-]+\/exec$/.test(u))return{error:'Link must look like https://script.google.com/macros/s/.../exec'};
      return{url:u};
    }
    async function pingUrl(url){
      const c=new AbortController(), t=setTimeout(()=>c.abort(),20000);
      try{
        const r=await fetch(url,{method:'POST',redirect:'follow',headers:{'Content-Type':'text/plain;charset=utf-8'},body:JSON.stringify({action:'ping'}),signal:c.signal});
        const j=JSON.parse(await r.text());
        if(j&&typeof j==='object'&&('ok' in j))return{ok:true};
        return{ok:false,error:'This link did not answer like a FB IDs Vault script'};
      }catch(e){
        return{ok:false,error:(e&&e.name==='AbortError')?'No answer from this link (timeout). Check your internet.':'Could not reach this link. Check internet, that Who has access is Anyone, and that the latest version is deployed.'};
      }finally{clearTimeout(t)}
    }
    async function testConn(){
      const v=checkUrl($('cUrl').value); if(v.error){cmsg(v.error,false);return}
      cmsg('Testing…'); $('cTest').disabled=true;
      const r=await pingUrl(v.url); $('cTest').disabled=false;
      cmsg(r.ok?'Connected. This sheet is ready.':r.error,r.ok);
    }
    async function addConn(){
      const v=checkUrl($('cUrl').value); if(v.error){cmsg(v.error,false);return}
      const ex=allConns().find(c=>c.url===v.url); if(ex){switchConn(ex.id);return}
      cmsg('Testing…'); $('cAdd').disabled=true;
      const r=await pingUrl(v.url); $('cAdd').disabled=false;
      if(!r.ok){cmsg(r.error,false);return}
      const l=savedConns(), id='c'+Date.now().toString(36);
      l.push({id,name:($('cName').value||'').trim()||('Sheet '+(l.length+1)),url:v.url});
      try{localStorage.setItem('uvconns',JSON.stringify(l))}catch(e){cmsg('Phone storage is full',false);return}
      switchConn(id);
    }
    async function switchConn(id){
      if(id===activeConn().id){closeModal();return}
      if(Q.length&&!(await ask(Q.length+' change(s) are still waiting for this sheet. They will be saved with this connection and resume when you return. Switch sheets?',{title:'Switch sheet?',ok:'Save & switch'})))return;
      saveQueue();
      try{CACHE_KEYS.filter(k=>k!=='uvq').forEach(k=>localStorage.removeItem(k));localStorage.removeItem('uvq');localStorage.setItem('uvact',id)}catch(e){}
      try{if(history.state&&history.state.m)history.replaceState(null,'')}catch(e){}
      location.reload();
    }
    async function delConn(id){
      const c=savedConns().find(x=>x.id===id); if(!c||id===activeConn().id)return;
      if(!(await ask('Remove "'+c.name+'" from this app? The Google Sheet and its data are not deleted.',{title:'Remove sheet?',ok:'Remove',danger:true})))return;
      try{localStorage.setItem('uvconns',JSON.stringify(savedConns().filter(x=>x.id!==id)))}catch(e){}
      renderConn();
    }
    drawConnInfo();
    setRet('return'); drawFields(); cnt();
    ['qty','rate'].forEach(i=>$(i).addEventListener('keydown',e=>{if(e.key==='Enter'){e.preventDefault();sell()}}));
    $('fUid').addEventListener('keydown',e=>{if(e.key==='Enter'){e.preventDefault();findUid()}});

    // Auto refresh every 15 seconds (picks up IDs pasted into the Sheet)
    setInterval(async()=>{
      if(document.hidden||$('app').classList.contains('hidden'))return;
      const failedRecently=Date.now()-(window.SYNCFAIL||0)<30000;   // back off 30 s after a failed sync
      if(Q.length||(!failedRecently&&Date.now()-LASTPULL>15000))await sync();
      renderStats(stats());
    },8000);
    // Auto sign-in (PIN saved on this device, valid for 24 hours)
    (async function(){
      try{
        await restoreOfflineCache();
        if(SNAP || Q.length) rebuild();
      }catch(e){}
      try{
        if(localStorage.getItem('uv')!==null){
          if(!localStorage.getItem('uvt'))lsSet('uvt',Date.now());
          if(sessionExpired()){lsDel('uv');lsDel('uvt');$('loginErr').textContent='Session expired after 24 hours. Enter your PIN again.';if(refreshBio())setTimeout(bioLogin,500);return}
        }
        PIN=localStorage.getItem('uv')||'';
      }catch(e){}
      refreshBio();
      try{
        const r=await call({action:'login'});
        if(r.ok) enter(r.stats);
        else { PIN=''; lsDel('uv'); lsDel('uvt'); }
      }catch(e){}
    })();
</script>

<script>
    /* ===== FB IDs Vault additions: auto-lock, screenshot block, backup, pull to refresh, back button ===== */
    (function(){
      const g=id=>document.getElementById(id);
      const lsGet=k=>{try{return localStorage.getItem(k)}catch(e){return null}};
      const lsPut=(k,v)=>{try{localStorage.setItem(k,v)}catch(e){}};
      const appOpen=()=>{const a=g('app');return !!a&&!a.classList.contains('hidden')};

      /* Auto-lock (minutes, 0 = off). Default 5. */
      const alMin=()=>{const v=lsGet('uval');return v===null?5:Number(v)||0};
      window.fbSetLow=v=>{LOW=Number(v)||50;lsPut('uvlow',String(LOW));segSet('lowSeg',String(LOW));try{renderStats(stats())}catch(e){}toast('Low stock alert: below '+LOW+' IDs')};
      window.fbSetAutoLock=v=>{lsPut('uval',String(Number(v)||0));segSet('alSeg',String(Number(v)||0));toast(Number(v)?'Auto-lock: '+v+' min':'Auto-lock is off');try{fbSettingsSummary()}catch(e){}};
      let hiddenAt=0;
      document.addEventListener('visibilitychange',()=>{
        if(document.hidden){hiddenAt=Date.now();return}
        const m=alMin();
        if(hiddenAt&&m>0&&appOpen()&&Date.now()-hiddenAt>m*60000){hiddenAt=0;lockApp();return}
        hiddenAt=0;
      },true);
      segSet('alSeg',String(alMin()));

      /* Screenshots on/off (Android: FLAG_SECURE). The switch is always visible: ON = screenshots allowed. */
      const hasAnd=()=>!!(window.Android&&Android.setSecure);
      const isBlocked=()=>{try{return !!Android.isSecure()}catch(e){return true}};
      function shotsUI(){
        const c=g('shotChk'),sub=g('shotSub'); if(!c||!sub)return;
        if(hasAnd()){const b=isBlocked();c.disabled=false;c.checked=!b;
          sub.textContent=b?'Off: screenshots and screen recording show a black screen, and the recent-apps preview is hidden.':'On: you can take screenshots. IDs can show in the recent-apps preview.'}
        else{c.checked=true;c.disabled=true;sub.textContent='Works only inside the Android app. In a browser the phone or PC decides.'}
        try{segSet('lowSeg',String(LOW))}catch(e){}
        fbSettingsSummary();
      }
      window.fbSetShots=allow=>{if(!hasAnd()){shotsUI();return}try{Android.setSecure(!allow);toast(allow?'Screenshots are allowed':'Screenshots are blocked')}catch(e){}shotsUI()};
      window.fbSetSecure=on=>fbSetShots(!on);
      function fbSettingsSummary(){
        const set=(id,t,c)=>{const e=g(id);if(e){e.textContent=t;e.className=c||''}};
        try{set('ssSheet',activeConn().name)}catch(e){}
        try{set('ssScript',!ONLINE?'Offline':SCRIPT_VER>=APP_VER?'Version '+SCRIPT_VER+', OK':SCRIPT_VER?'Version '+SCRIPT_VER+', old':'Old, update it',!ONLINE?'':SCRIPT_VER>=APP_VER?'ok':'warn')}catch(e){}
        set('ssShot',hasAnd()?(isBlocked()?'Blocked':'Allowed'):'Browser',hasAnd()?(isBlocked()?'ok':'warn'):'');
        set('ssLock',alMin()?alMin()+' min':'Off',alMin()?'ok':'warn');
      }
      window.fbSettingsSummary=fbSettingsSummary;
      const _showTab=window.showTab; window.showTab=function(t){_showTab(t);if(t==='sec'){shotsUI()}};
      shotsUI();

      /* Back button (called from the Android app) */
      window.fbBack=function(){
        if(_dr){dlgDone(false);return true}
        if(document.querySelector('.modal:not(.hidden)')){closeModal();return true}
        const a=g('app');
        if(a&&a.classList.contains('menu-open')){toggleMenu(false);return true}
        if(appOpen()){const on=document.querySelector('#nav button.on');if(on&&on.dataset.t!=='sell'){showTab('sell');return true}}
        return false;
      };

      /* Encrypted backup: cached inventory/sales + pending operations + app settings. PIN and 2FA/cookies are excluded. */
      const BACKUP_KEYS=['uvconns','uvact','uvnames','uval','uvrepo','uvlow','uvadl','uvsell'];
      const b64=a=>{let s='';new Uint8Array(a).forEach(x=>s+=String.fromCharCode(x));return btoa(s)};
      const un64=s=>Uint8Array.from(atob(s),c=>c.charCodeAt(0));
      const encText=new TextEncoder(),decText=new TextDecoder();
      async function backupKey(pass,salt){
        const raw=await crypto.subtle.importKey('raw',encText.encode(pass),'PBKDF2',false,['deriveKey']);
        return crypto.subtle.deriveKey({name:'PBKDF2',salt,iterations:250000,hash:'SHA-256'},raw,{name:'AES-GCM',length:256},false,['encrypt','decrypt']);
      }
      window.fbBackupExport=async function(){
        const m=g('bkMsg');m.textContent='';
        const pass=prompt('Create a backup password (at least 10 characters). You will need it to restore this file.');
        if(pass===null)return;
        if(pass.length<10){m.textContent='Use a backup password with at least 10 characters.';return}
        if(!window.crypto||!crypto.subtle){m.textContent='Encrypted backup is not supported in this browser. Use the latest Chrome over HTTPS.';return}
        try{
          const settings={};BACKUP_KEYS.forEach(k=>{const v=lsGet(k);if(v!==null)settings[k]=v});
          const payload={app:'FBIDsVault',v:2,date:new Date().toISOString(),connection:{id:activeConn().id,url:activeConn().url},settings,snapshot:SNAP,queue:Q};
          const salt=crypto.getRandomValues(new Uint8Array(16)),iv=crypto.getRandomValues(new Uint8Array(12)),key=await backupKey(pass,salt);
          const cipher=await crypto.subtle.encrypt({name:'AES-GCM',iv},key,encText.encode(JSON.stringify(payload)));
          const file={app:'FBIDsVault',v:2,alg:'PBKDF2-SHA256/AES-256-GCM',salt:b64(salt),iv:b64(iv),cipher:b64(cipher)};
          const d=new Date(),p=n=>String(n).padStart(2,'0');
          saveFile('FBIDsVault-full-backup-'+d.getFullYear()+p(d.getMonth()+1)+p(d.getDate())+'.json',JSON.stringify(file),'application/json');
          m.style.color='var(--ok)';m.textContent='Encrypted backup created. Keep the password safe; it cannot be recovered.';
        }catch(e){m.textContent='Backup failed: '+((e&&e.message)||'browser encryption error')}
      };
      window.fbBackupImport=function(inp){
        const m=g('bkMsg'),f=inp.files&&inp.files[0];m.textContent='';m.style.color='';
        if(!f)return;
        const r=new FileReader();
        r.onload=async()=>{
          try{
            const file=JSON.parse(String(r.result));
            if(!file||file.app!=='FBIDsVault'||file.v!==2||file.alg!=='PBKDF2-SHA256/AES-256-GCM')throw new Error('Unsupported backup format');
            if(!window.crypto||!crypto.subtle)throw new Error('Encrypted backup is not supported in this browser');
            const pass=prompt('Enter the password used when this backup was created.');
            if(pass===null){inp.value='';return}
            const key=await backupKey(pass,un64(file.salt));
            const plain=await crypto.subtle.decrypt({name:'AES-GCM',iv:un64(file.iv)},key,un64(file.cipher));
            const o=JSON.parse(decText.decode(plain));
            if(!o||o.app!=='FBIDsVault'||o.v!==2||!o.settings||!Array.isArray(o.queue))throw new Error('Backup contents are invalid');
            BACKUP_KEYS.forEach(k=>{if(typeof o.settings[k]==='string')lsPut(k,o.settings[k])});
            const current=activeConn();
            if(o.connection&&o.connection.url===current.url){
              if(o.snapshot&&typeof o.snapshot==='object'){lsPut('uvs',JSON.stringify(o.snapshot));lsPut('uvs_'+current.id,JSON.stringify(o.snapshot));}
              lsPut('uvq_'+current.id,JSON.stringify(o.queue));lsPut('uvq',JSON.stringify(o.queue));
            }else{
              m.textContent='Settings restored. Cached stock/sales were not restored because this backup belongs to a different Google Sheet.';
              m.style.color='var(--warn)';inp.value='';setTimeout(()=>location.reload(),1400);return;
            }
            m.style.color='var(--ok)';m.textContent='Encrypted backup restored. Reloading...';
            setTimeout(()=>location.reload(),900);
          }catch(e){m.style.color='var(--bad)';m.textContent='Restore failed. Check the backup password and file. '+((e&&e.message)||'')}
          inp.value='';
        };
        r.onerror=()=>{m.textContent='Could not read the file.'};
        r.readAsText(f);
      };

      /* Pull down to refresh (top of the page only) */
      let y0=null,x0=0,t0=null;
      document.addEventListener('touchstart',e=>{
        if(!appOpen()||window.scrollY>0||document.querySelector('.modal:not(.hidden)')){y0=null;return}
        const t=e.touches[0];y0=t.clientY;x0=t.clientX;t0=e.target;
      },{passive:true});
      document.addEventListener('touchend',e=>{
        if(y0===null)return;const t=e.changedTouches[0],dy=t.clientY-y0,dx=Math.abs(t.clientX-x0);y0=null;
        if(dy>120&&dx<60&&window.scrollY<=0&&!(t0&&t0.closest&&t0.closest('textarea,input,select,.uids,.nchips,.bars'))){try{refreshNow()}catch(er){}}
      },{passive:true});
    })();
</script>

<script>
    /* ===== FB IDs Vault: background loading + update check (GitHub Releases) ===== */
    (function(){
      /* >>> Set this to your GitHub "username/repository" (the repository must be public) <<< */
      const DEFAULT_REPO='YOUR_GITHUB_USERNAME/FB-IDs-Vault';

      const g=id=>document.getElementById(id);
      const lsGet=k=>{try{return localStorage.getItem(k)}catch(e){return null}};
      const lsPut=(k,v)=>{try{localStorage.setItem(k,v)}catch(e){}};
      const appOpen=()=>{const a=g('app');return !!a&&!a.classList.contains('hidden')};
      const hasAnd=()=>!!(window.Android&&Android.appVersion);

      /* --- Load everything in the background so every tab opens instantly --- */
      function warm(){setTimeout(()=>{try{loadHistory()}catch(e){}try{loadCust()}catch(e){}},600)}
      let stopped=false;
      // The main 8-second scheduler owns synchronization; this timer only refreshes
      // non-critical history/customer panels to avoid duplicate sync traffic.
      setInterval(()=>{
        if(stopped||!appOpen()||document.hidden||(typeof BUSY!=='undefined'&&BUSY>0))return;
        warm();
      },90000);
      document.addEventListener('visibilitychange',()=>{if(!document.hidden)stopped=false});

      /* --- Update: check, background download, install --- */
      const nums=v=>String(v||'').replace(/^[^0-9]*/,'').split('.').map(x=>parseInt(x,10)||0);
      function newer(a,b){const x=nums(a),y=nums(b);for(let i=0;i<Math.max(x.length,y.length);i++){const d=(x[i]||0)-(y[i]||0);if(d)return d>0}return false}
      const getRepo=()=>(lsGet('uvrepo')||DEFAULT_REPO).trim();
      const repoSet=()=>/^[\w.-]+\/[\w.-]+$/.test(getRepo())&&!/^YOUR_/.test(getRepo());
      window.fbSetRepo=v=>{v=String(v||'').trim().replace(/^https?:\/\/github\.com\//i,'').replace(/\.git$/i,'').replace(/\/$/,'');lsPut('uvrepo',v);g('repoIn').value=v;lsPut('uvupd','0');toast(repoSet()?'Update source saved':'Use the form username/repo')};
      const autoDl=()=>lsGet('uvadl')!=='0';
      window.fbSetAutoDl=on=>{lsPut('uvadl',on?'1':'0');toast(on?'Updates will download in the background':'Auto-download is off')};

      async function latest(){
        const c=new AbortController(),t=setTimeout(()=>c.abort(),12000);
        try{
          const r=await fetch('https://api.github.com/repos/'+getRepo()+'/releases/latest',{headers:{Accept:'application/vnd.github+json'},signal:c.signal});
          if(r.status===404)return{none:true};
          if(!r.ok)throw 0;
          const j=await r.json();
          const apk=(j.assets||[]).find(a=>/\.apk$/i.test(a.name));
          return{ver:String(j.tag_name||''),url:apk?apk.browser_download_url:j.html_url,apk:!!apk,page:j.html_url};
        }finally{clearTimeout(t)}
      }
      let UPD=null,UST='idle',UPCT=0;   // idle | available | downloading | ready | fail
      function updHtml(later){
        const v=UPD?esc(UPD.ver.replace(/^v/i,'')):'';
        if(UST==='downloading')return '<div class="t"><b>Downloading update '+v+'</b><div class="pbar"><i style="width:'+UPCT+'%"></i></div></div><span class="pct">'+UPCT+'%</span>';
        if(UST==='ready')return '<div class="t"><b>'+(v?'Update '+v:'An update')+' is ready.</b> Tap Install. Your data stays in the Google Sheet.</div><button class="btn" onclick="fbInstall()">Install now</button>';
        if(UST==='fail')return '<div class="t"><b>Download failed.</b> Check your internet and try again.</div><button class="btn" onclick="fbDownload()">Retry</button>';
        if(UST==='available')return '<div class="t"><b>New version '+v+' is available.</b></div><button class="btn" onclick="fbDownload()">'+(UPD&&UPD.apk?'Download':'Open')+'</button>'+(later?'<button class="x" onclick="fbLater()">Later</button>':'');
        return '';
      }
      function paintUpd(){
        const h=updHtml(true),m=document.querySelector('main');let d=g('updBar');
        if(!h){if(d)d.remove()}else if(m){if(!d){d=document.createElement('div');d.id='updBar';d.className='verwarn updbar';m.insertBefore(d,m.firstChild)}d.innerHTML=h}
        const p=g('updPanel');if(p){const k=updHtml(false);p.innerHTML=k;p.classList.toggle('hidden',!k)}
      }
      window.onUpdProgress=p=>{UST='downloading';UPCT=p;paintUpd()};
      window.onUpdReady=()=>{UST='ready';paintUpd();toast('Update downloaded, ready to install')};
      window.onUpdFail=()=>{UST='fail';paintUpd()};
      window.fbDownload=()=>{
        if(!UPD)return;
        if(!UPD.apk){try{Android.openUrl(UPD.page||UPD.url)}catch(e){}return}
        UST='downloading';UPCT=0;paintUpd();
        try{Android.downloadUpdate(UPD.url)}catch(e){UST='fail';paintUpd()}
      };
      window.fbInstall=()=>{try{Android.installUpdate()}catch(e){}};
      window.fbLater=()=>{if(UPD)lsPut('uvskip',UPD.ver);const d=g('updBar');if(d)d.remove()};

      window.fbCheckUpdate=async function(manual){
        if(!hasAnd())return;
        const msg=g('updMsg'),btn=g('updBtn');let cur='';try{cur=Android.appVersion()}catch(e){}
        if(UST==='downloading'){if(manual)toast('Update is downloading');return}
        if(manual){msg.style.color='';msg.textContent='Checking...';btn.disabled=true}
        try{
          if(!repoSet()){if(manual)msg.textContent='Enter your GitHub repository above (username/repo) first.';return}
          const u=await latest();
          lsPut('uvupd',String(Date.now()));
          if(u.none||!u.ver){if(manual)msg.textContent='No release published yet.';return}
          if(newer(u.ver,cur)){
            UPD=u;lsPut('uvupdver',u.ver);
            let rdy=false;try{rdy=Android.updateReady()}catch(e){}
            if(rdy)UST='ready';
            else if(autoDl()&&u.apk){fbDownload();return}
            else UST='available';
            if(UST!=='available'||manual||lsGet('uvskip')!==u.ver)paintUpd();
            if(manual){msg.style.color='var(--brand)';msg.textContent='Version '+u.ver.replace(/^v/i,'')+' is available.'}
          }else{
            if(UST!=='downloading'){UST='idle';paintUpd()}
            if(manual){msg.style.color='var(--ok)';msg.textContent='You have the latest version ('+cur+').'}
          }
        }catch(e){if(manual){msg.style.color='';msg.textContent='Could not check. Check your internet.'}}
        finally{if(manual)btn.disabled=false}
      };
      if(hasAnd()){
        const c=g('updCard');if(c)c.classList.remove('hidden');
        const nb=g('navUpd');if(nb)nb.classList.remove('hidden');
        try{g('verNow').textContent=Android.appVersion()}catch(e){}
        {const r=lsGet('uvrepo');if(r)g('repoIn').value=r}
        const ac=g('adlChk');if(ac)ac.checked=autoDl();
      }
      /* background: check when the app opens, when it comes back to the front, and every 10 minutes (at most once per 30 minutes) */
      function autoUpd(){
        if(!hasAnd())return;
        try{if(UST==='idle'&&Android.updateReady()){UST='ready';UPD=UPD||{ver:lsGet('uvupdver')||'',url:'',apk:true};paintUpd()}}catch(e){}
        if(!repoSet()||Date.now()-Number(lsGet('uvupd')||0)<30*60*1000)return;
        setTimeout(()=>fbCheckUpdate(false),3000);
      }
      setInterval(()=>{if(appOpen()&&!document.hidden)autoUpd()},10*60*1000);
      document.addEventListener('visibilitychange',()=>{if(!document.hidden&&appOpen())autoUpd()});
      /* "Synced 12s ago" next to the status pill */
      setInterval(()=>{
        const e=g('syncAge');if(!e||!appOpen())return;
        const s=LASTPULL?Math.round((Date.now()-LASTPULL)/1000):0;
        e.textContent=!s?'':s<10?'Synced just now':s<60?'Synced '+s+'s ago':'Synced '+Math.round(s/60)+' min ago';
      },5000);

      /* run when the app opens (after login / auto sign-in) */
      /* remember the last Names type, Gender, mode and rate */
      const _ut=window.updTot;
      window.updTot=function(){const r=_ut.apply(this,arguments);lsPut('uvsell',JSON.stringify({ty:SEL.ty,ge:SEL.ge,m:MODE,r:$('rate').value}));return r};
      function restoreSell(){try{const o=JSON.parse(lsGet('uvsell')||'{}');SEL.ty=o.ty||'';SEL.ge=o.ge||'';if(o.m)setMode(o.m);if(o.r&&!$('rate').value)$('rate').value=o.r;drawCats()}catch(e){}}
      const _enter=window.enter;
      if(typeof _enter==='function'){window.enter=function(){const r=_enter.apply(this,arguments);try{restoreSell()}catch(e){}try{warm();autoUpd()}catch(e){}return r}}
    })();
</script>

<script>
    /* Offline app-shell cache. Works when this app is hosted on HTTPS (or localhost). */
    (function(){
      if (!('serviceWorker' in navigator) || !/^https?:$/.test(location.protocol)) return;
      window.addEventListener('load', function(){
        navigator.serviceWorker.register('./sw.js', {scope:'./'}).catch(function(){
          console.warn('Offline app-shell caching is unavailable on this hosting path.');
        });
      });
    })();
</script>

<script>
    /* ===== Used IDs: separate stock + separate sales ===== */
    var UM='normal', UL=[];
    function uSetMode(m){UM=m;document.querySelectorAll('#uSeg button').forEach(function(b){b.classList.toggle('on',b.dataset.m===m)})}
    function uStatsDraw(s){if(!s)return;$('uAv').textContent=money(s.available);$('uSold').textContent=money(s.sold);$('uEarn').textContent=money(s.earn)}
    function uDraw(){
      var box=$('uList'); if(!UL.length){box.innerHTML='<div class="empty">No used orders yet.</div>';return}
      box.innerHTML=UL.map(function(h,i){return '<div class="h-item'+(h.status==='Undone'?' undone':'')+'"><div class="who"><b>'+esc(h.customer)+' <span class="tag">Used</span></b><span>Order #'+h.order+', '+esc(h.date)+(h.amount?', '+money(h.amount):'')+(h.status==='Undone'?', undone':'')+'</span></div><span class="qty">'+h.qty+'</span><button class="btn sm ghost" onclick="uCopy('+i+')">'+ic('copy')+'Copy</button><button class="btn sm ghost" onclick="uSave('+i+')">'+ic('down')+'.txt</button>'+(h.status==='Undone'?'':'<button class="btn sm ghost" onclick="uUndo('+h.order+')">'+ic('undo')+'Undo</button>')+'</div>'}).join('');
    }
    async function usedLoad(){
      var a=await run({action:'usedstats'}); if(a)uStatsDraw(a.ustats);
      var r=await run({action:'usedorders',month:($('uMonth')||{}).value||''}); if(!r)return; UL=r.orders; uDraw();
    }
    async function usedSell(){
      $('uSellErr').textContent=''; var customer=$('uCust').value.trim(), b=$('uSellBtn'); b.disabled=true;
      var r=await run(Object.assign({action:'usedsell',customer:customer,qty:$('uQty').value,rate:$('uRate').value,mode:UM,freshN:($('uMixN')||{}).value},USEL),'uSellErr');
      b.disabled=false; if(!r)return;
      $('uResT').textContent=r.lines.length+' used IDs for '+customer+' (Order #'+r.order+(r.amount?', '+money(r.amount):'')+')';
      $('uOut').textContent=r.lines.join('\n'); $('uRes').classList.remove('hidden');
      uStatsDraw(r.ustats); $('uCust').value=''; $('uQty').value=''; usedLoad();
    }
    async function usedAdd(){
      $('uAddErr').textContent=''; var b=$('uAddBtn'); b.disabled=true;
      var r=await run({action:'usedadd',text:$('uTxt').value,hasPw:$('uHasPw').checked,pass:$('uPass').value.trim()},'uAddErr');
      b.disabled=false; if(!r)return;
      $('uTxt').value=''; uStatsDraw(r.ustats); toast(r.added+' used IDs added'+(r.duplicates?', '+r.duplicates+' already there':''));
    }
    function uCopy(i){copyText(UL[i].lines.join('\n'))}
    function uSave(i){saveTxt(UL[i].lines.join('\n'),UL[i].customer+'_used'+UL[i].order)}
    async function uUndo(o){
      if(!(await ask('Undo used order #'+o+'? Its IDs go back to the Used stock.',{title:'Undo order?',ok:'Undo order',danger:true})))return;
      var r=await run({action:'usedundo',order:o}); if(r){toast('Order #'+o+' undone');usedLoad()}
    }
    (function(){var s=window.showTab;window.showTab=function(t){s(t);if(t==='used')usedLoad()}})();
</script>
<script>
    /* ===== v11: activity log, clipboard clear, used-orders search ===== */
    async function auditLoad(){
      var b=$('audBtn'); b.disabled=true; $('audOut').innerHTML='<div class="skel"></div><div class="skel"></div>';
      var r=await run({action:'audit'}); b.disabled=false;
      if(!r){$('audOut').innerHTML='<div class="empty">Could not load the log.</div>';return}
      $('audOut').innerHTML=r.list.length?r.list.map(function(x){return '<div class="h-item"><div class="who"><b>'+esc(x.action)+'</b><span>'+esc(x.time)+(x.detail?', '+esc(x.detail):'')+'</span></div></div>'}).join(''):'<div class="empty">No activity yet.</div>';
    }
    function uDraw(){
      var box=$('uList'), q=($('uQ')?$('uQ').value:'').trim().toLowerCase(), rows=[];
      UL.forEach(function(h,i){if(!q||String(h.customer).toLowerCase().indexOf(q)>=0)rows.push([h,i])});
      if(!rows.length){box.innerHTML='<div class="empty">'+(UL.length?'No order matches.':'No used orders yet.')+'</div>';return}
      box.innerHTML=rows.map(function(p){var h=p[0],i=p[1];return '<div class="h-item'+(h.status==='Undone'?' undone':'')+'"><div class="who"><b>'+esc(h.customer)+' <span class="tag">Used</span></b><span>Order #'+h.order+', '+esc(h.date)+(h.amount?', '+money(h.amount):'')+(h.status==='Undone'?', undone':'')+'</span></div><span class="qty">'+h.qty+'</span><button class="btn sm ghost" onclick="uCopy('+i+')">'+ic('copy')+'Copy</button><button class="btn sm ghost" onclick="uSave('+i+')">'+ic('down')+'.txt</button>'+(h.status==='Undone'?'':'<button class="btn sm ghost" onclick="uUndo('+h.order+')">'+ic('undo')+'Undo</button>')+'</div>'}).join('');
    }
    (function(){
      var c=window.copyText;
      window.copyText=function(t){c(t);if(localStorage.getItem('uvclip')!=='1')return;clearTimeout(window.__cl);window.__cl=setTimeout(function(){try{navigator.clipboard.writeText(' ')}catch(e){}},60000)};
      window.fbSetClip=function(on){try{localStorage.setItem('uvclip',on?'1':'0')}catch(e){}toast(on?'Clipboard clears 60 sec after copying':'Clipboard auto-clear is off')};
      var k=$('clipChk');if(k)k.checked=localStorage.getItem('uvclip')==='1';
    })();
</script>
<script>
    /* ===== v12: return from order, move to Used, bulk UID check ===== */
    function odRetSel(){return Array.prototype.slice.call(document.querySelectorAll('.odc:checked')).map(function(x){return x.value})}
    function odRetCnt(){$('odRetN').textContent=odRetSel().length+' selected'}
    function odRetAll(on){document.querySelectorAll('.odc').forEach(function(x){x.checked=on});odRetCnt()}
    function odRetToggle(){
      var b=$('odRetBox'); if(!b.classList.contains('hidden')){b.classList.add('hidden');return}
      $('odRetList').innerHTML=OD.uids.map(function(u){return '<label class="chk" style="margin:4px 0"><input type="checkbox" class="odc" value="'+esc(u)+'" onchange="odRetCnt()"><span style="font-family:ui-monospace,Consolas,monospace">'+esc(u)+'</span></label>'}).join('');
      b.classList.remove('hidden'); odRetCnt();
    }
    async function odRetGo(toUsed){
      var ids=odRetSel(); if(!ids.length){toast('Select at least one ID');return}
      var msg=toUsed?'Move '+ids.length+' ID(s) to the Used stock? They leave this order and the amount is reduced.':'Return '+ids.length+' ID(s) to stock? They leave this order and the amount is reduced.';
      if(!(await ask(msg,{title:toUsed?'Move to Used?':'Return IDs?',ok:toUsed?'Move':'Return',danger:true})))return;
      var r=await run({action:toUsed?'toused':'returns',uids:ids}); if(!r)return;
      toast((r.done||[]).length+(toUsed?' IDs moved to Used stock':' IDs returned to stock'));
      renderStats(r.stats); closeModal(); loadHistory();
    }
    (function(){var o=window.openOrder;window.openOrder=async function(a,b){await o(a,b);$('odRetBox').classList.add('hidden');$('odRet').classList.toggle('hidden',a.status==='Undone'||a.status==='Pending')}})();
    var BKL=[], BKN={stock:'In stock',sold:'Sold',used:'In used stock',bad:'Bad',none:'Not found'};
    async function bulkCheck(){
      var ids=parseUidList($('bkTxt').value); $('bkErr').textContent='';
      if(!ids.length){$('bkErr').textContent='Paste at least one UID';return}
      var b=$('bkBtn'); b.disabled=true; var r=await run({action:'bulkfind',uids:ids},'bkErr'); b.disabled=false; if(!r)return;
      BKL=r.list; var C={stock:0,sold:0,used:0,bad:0,none:0}; BKL.forEach(function(x){C[x.w]++});
      $('bkSum').innerHTML=Object.keys(C).filter(function(k){return C[k]}).map(function(k){return '<span class="ac '+(k==='none'||k==='bad'?'warn':'ok')+'">'+BKN[k]+': '+C[k]+'</span>'}).join('');
      $('bkOut').textContent=BKL.map(function(x){return x.u+'  '+BKN[x.w]+(x.c?' ('+x.c+(x.o?', #'+x.o:'')+')':'')}).join('\n');
    }
    function bkCopyMissing(){var a=BKL.filter(function(x){return x.w==='none'}).map(function(x){return x.u});a.length?copyText(a.join('\n')):toast('Nothing missing')}
</script>
<script>
    /* ===== v13: UID checker, money, staff PIN, rates, warranty, receipt ===== */
    var CKL=[], CKSTOP=0, CKN={live:'Live',dead:'Dead',unknown:'Unknown'};
    async function ckRun(){
      var ids=parseUidList($('ckTxt').value).slice(0,2000); $('ckErr').textContent='';
      if(!ids.length){$('ckErr').textContent='Paste at least one UID';return}
      CKL=[];CKSTOP=0;$('ckBtn').disabled=true;$('ckStop').classList.remove('hidden');
      for(var i=0;i<ids.length&&!CKSTOP;i+=50){
        $('ckProg').textContent='Checking '+Math.min(i+50,ids.length)+' of '+ids.length+'...';
        var r=null; try{r=await net({action:'checkuids',uids:ids.slice(i,i+50)})}catch(e){$('ckErr').textContent='No internet, or no answer from the sheet';break}
        if(!r||!r.ok){$('ckErr').textContent=(r&&r.error)||'Check failed';break}
        CKL=CKL.concat(r.list); ckDraw();
      }
      $('ckBtn').disabled=false;$('ckStop').classList.add('hidden');$('ckProg').textContent=CKSTOP?'Stopped':'Done';
    }
    function ckDraw(){
      var C={live:0,dead:0,unknown:0}; CKL.forEach(function(x){C[x.s]++});
      $('ckSum').innerHTML=['live','dead','unknown'].map(function(k){return '<span class="ac '+(k==='live'?'ok':'warn')+'">'+CKN[k]+': '+C[k]+'</span>'}).join('');
      $('ckOut').textContent=CKL.map(function(x){return x.u+'  '+CKN[x.s]}).join('\n');
    }
    function ckCopy(w){var a=CKL.filter(function(x){return w==='all'||x.s===w}).map(function(x){return w==='all'?x.u+'  '+x.s.toUpperCase():x.u});a.length?copyText(a.join('\n')):toast('Nothing to copy')}
    function ckRetry(){var a=CKL.filter(function(x){return x.s==='unknown'}).map(function(x){return x.u});if(!a.length){toast('No unknown IDs');return}$('ckTxt').value=a.join('\n');ckRun()}

    var MN=null;
    async function moneyLoad(){var r=await run({action:'money'});if(!r)return;MN=r;moneyDraw()}
    function moneyDraw(){
      var r=MN,td=r.dues.reduce(function(a,d){return a+(d.bal>0?d.bal:0)},0),P=r.per,R=JSON.parse(localStorage.getItem('uvrates')||'{}');
      var row=function(k,l){var x=P[k];return '<tr><td>'+l+'</td><td>'+money(x.n)+'</td><td>'+money(x.earn)+'</td><td>'+money(x.cost)+'</td><td><b style="color:'+(x.profit>=0?'var(--ok)':'var(--bad)')+'">'+money(x.profit)+'</b></td></tr>'};
      var h='<section class="card"><h3>Profit report</h3><p class="sub">Profit = earned minus cost per ID sold.</p><table class="cgrid"><tr><th></th><th>IDs</th><th>Earned</th><th>Cost</th><th>Profit</th></tr>'+row('today','Today')+row('month','Month')+row('all','All')+'</table>'
       +'<div class="row2" style="margin-top:12px"><div class="field"><label for="mCost">Cost per ID (main)</label><input id="mCost" type="number" inputmode="decimal" value="'+r.cost+'"></div><div class="field"><label for="mUCost">Cost per ID (used)</label><input id="mUCost" type="number" inputmode="decimal" value="'+r.ucost+'"></div></div><button class="btn sm" onclick="saveCost()">Save costs</button><div class="err" id="mcErr"></div></section>';
      h+='<section class="card"><h3>Udhaar / Payments</h3><p class="sub">Track what customers still owe you. Total pending: <b>'+money(td)+'</b></p>'
       +(r.dues.length?r.dues.map(function(d){return '<div class="h-item"><div class="who"><b>'+esc(d.name)+'</b><span>'+(d.bal>0?'owes you':'paid in advance')+'</span></div><span class="qty">'+money(Math.abs(d.bal))+'</span><button class="btn sm ghost" data-n="'+esc(d.name)+'" onclick="$(\'mCust\').value=this.dataset.n;$(\'mAmt\').focus()">Payment</button></div>'}).join(''):'<div class="empty">No pending udhaar.</div>')
       +'<div class="row3" style="margin-top:14px"><div class="field"><label for="mCust">Customer</label><input id="mCust" autocomplete="off" maxlength="60"></div><div class="field"><label for="mAmt">Amount</label><input id="mAmt" type="number" inputmode="decimal" min="0"></div><div class="field"><label for="mNote">Note</label><input id="mNote" maxlength="100"></div></div>'
       +'<div class="acts"><button class="btn sm" onclick="ledAdd(\'due\')">Udhaar diya</button><button class="btn sm ghost" onclick="ledAdd(\'paid\')">Payment mili</button><button class="btn sm ghost" onclick="duesCsv()">Export dues</button></div><div class="err" id="mErr"></div>'
       +(r.recent.length?'<p class="sub" style="margin:14px 0 6px">Recent entries</p>'+r.recent.map(function(x){return '<div class="sub" style="margin:2px 0">'+esc(x.date)+', '+esc(x.customer)+': '+(x.kind==='paid'?'payment ':'udhaar ')+money(x.amount)+(x.note?' ('+esc(x.note)+')':'')+'</div>'}).join(''):'')+'</section>';
      h+='<section class="card"><h3>Suppliers</h3><p class="sub">Type a supplier name when adding stock. Bad % shows which supplier gives dead IDs.</p>'
       +(r.suppliers.length?'<table class="cgrid"><tr><th>Supplier</th><th>IDs</th><th>Bad</th><th>Bad %</th></tr>'+r.suppliers.map(function(s){return '<tr><td>'+esc(s.name)+'</td><td>'+money(s.total)+'</td><td>'+money(s.bad)+'</td><td><b>'+(s.total?Math.round(s.bad/s.total*100):0)+'%</b></td></tr>'}).join('')+'</table>':'<div class="empty">No supplier data yet.</div>')+'</section>';
      h+='<section class="card"><h3>Rate by category</h3><p class="sub">When you pick Names type and Gender on the Sell tab, this rate fills in by itself. Saved on this device.</p><table class="cgrid"><tr><th></th>'+GENS.map(function(g){return '<th>'+g[1]+'</th>'}).join('')+'</tr>'
       +TYPES.map(function(t){return '<tr><td>'+t[1]+'</td>'+GENS.map(function(g){return '<td><input class="rt" data-k="'+t[0]+g[0]+'" type="number" inputmode="decimal" value="'+(R[t[0]+g[0]]||'')+'" style="padding:6px 4px;text-align:center"></td>'}).join('')+'</tr>'}).join('')+'</table>'
       +'<div class="field" style="margin-top:12px"><label for="mWar">Replacement warranty (hours)</label><input id="mWar" type="number" inputmode="numeric" value="'+(localStorage.getItem('uvwar')||24)+'"></div><button class="btn sm" onclick="saveRates()">Save rates and warranty</button></section>';
      $('moneyBox').innerHTML=h;
    }
    async function saveCost(){var r=await run({action:'setcost',cost:$('mCost').value,ucost:$('mUCost').value},'mcErr');if(r){toast('Costs saved');moneyLoad()}}
    async function ledAdd(kind){
      $('mErr').textContent='';var r=await run({action:'ledgeradd',customer:$('mCust').value,amount:$('mAmt').value,kind:kind,note:$('mNote').value},'mErr');
      if(r){toast(kind==='paid'?'Payment saved':'Udhaar saved');moneyLoad()}
    }
    function saveRates(){
      var R={};document.querySelectorAll('.rt').forEach(function(x){if(x.value!=='')R[x.dataset.k]=x.value});
      try{localStorage.setItem('uvrates',JSON.stringify(R));localStorage.setItem('uvwar',String(Number($('mWar').value)||24))}catch(e){}
      toast('Saved')
    }
    function rateFill(){
      var R={};try{R=JSON.parse(localStorage.getItem('uvrates')||'{}')}catch(e){}
      var k=(SEL.ty||'')+(SEL.ge||''),v=R[k],el=$('rate');
      if(k.length===2&&v&&(el.value===''||el.value===AUTO||el.dataset.rf==='1')){el.value=v;AUTO=String(v);el.dataset.rf='1';try{updTot()}catch(e){}}
    }
    (function(){
      var d=window.drawCats;window.drawCats=function(){d();rateFill()};
      $('rate').addEventListener('input',function(){this.dataset.rf=''});
      var s=window.showTab;window.showTab=function(t){s(t);if(t==='money')moneyLoad()};
      var war=function(ids){var hrs=Number(localStorage.getItem('uvwar')||24);return ids.filter(function(u){var x=DB.sold[u];return x&&Date.now()-Number(x.date)>hrs*3600000}).length};
      var rr=window.runRet;window.runRet=async function(){
        if(RETM==='replace'){var n=war(parseUidList($('retTxt').value));
          if(n&&!(await ask(n+' of these IDs were sold more than '+(localStorage.getItem('uvwar')||24)+' hours ago (warranty over). Replace anyway?',{title:'Warranty over',ok:'Replace anyway',danger:true})))return}
        return rr()};
      var ru=window.replaceUid;window.replaceUid=async function(){
        if(war([$('fUid').value.trim()])&&!(await ask('This ID was sold more than '+(localStorage.getItem('uvwar')||24)+' hours ago (warranty over). Replace anyway?',{title:'Warranty over',ok:'Replace anyway',danger:true})))return;
        return ru()};
    })();
    async function saveStaffPin(){var r=await run({action:'setstaffpin',newPin:$('stPin').value.trim()},'stErr');if(r){toast(r.removed?'Staff PIN removed':'Staff PIN saved');$('stPin').value=''}}
    function odReceipt(){var o=OD;shareText('FB IDs Vault\nReceipt, Order #'+o.order+'\nCustomer: '+o.customer+'\nDate: '+o.date+'\nQuantity: '+o.qty+' IDs'+(Number(o.rate)?'\nRate: '+money(o.rate):'')+(Number(o.amount)?'\nTotal: '+money(o.amount):'')+'\nThank you!')}
</script>
<script>
    /* ===== v14: checker extras, dues export ===== */
    function ckLoadStock(){var a=DB.stock.slice(0,2000);if(!a.length){toast('Stock is empty');return}$('ckTxt').value=a.join('\n');toast(a.length+' IDs loaded'+(DB.stock.length>2000?' (first 2000)':''))}
    async function ckRemoveDead(){
      var a=CKL.filter(function(x){return x.s==='dead'}).map(function(x){return x.u});
      if(!a.length){toast('No dead IDs');return}
      if(!(await ask('Move '+a.length+' dead ID(s) to Bad and remove them from stock? Note: Dead also includes live accounts that have no profile photo. IDs already sold are not touched.',{title:'Remove dead IDs?',ok:'Remove',danger:true})))return;
      var r=await run({action:'markbad',uids:a}); if(!r)return;
      var n=r.removed+r.removedUsed; toast(n+' moved to Bad'+(a.length>n?', '+(a.length-n)+' were not in stock':'')); renderStats(r.stats);
    }
    function duesCsv(){var q=function(v){return '"'+String(v==null?'':v).replace(/"/g,'""')+'"'};saveFile('udhaar.csv','\ufeff'+['Customer,Balance'].concat(MN.dues.map(function(d){return [d.name,d.bal].map(q).join(',')})).join('\n'),'text/csv')}
</script>
<script>
    /* ===== v15: cleaner UID checker layout ===== */
    var CKL=[],CKSTOP=0,CKN={live:'Live',dead:'Dead',unknown:'Unknown'},CKF='';
    function ckCnt(){var n=parseUidList($('ckTxt').value).length;$('ckCnt').textContent=money(n)+' UID'+(n===1?'':'s')+(n>2000?' (only the first 2000 are checked)':'')}
    function ckClear(){$('ckTxt').value='';ckCnt()}
    function ckLoadStock(){var a=DB.stock.slice(0,2000);if(!a.length){toast('Stock is empty');return}$('ckTxt').value=a.join('\n');ckCnt();toast(a.length+' IDs loaded'+(DB.stock.length>2000?' (first 2000)':''))}
    async function ckRun(){
      var ids=parseUidList($('ckTxt').value).slice(0,2000); $('ckErr').textContent='';
      if(!ids.length){$('ckErr').textContent='Paste at least one UID';return}
      CKL=[];CKSTOP=0;CKF='';$('ckBtn').disabled=true;$('ckStop').classList.remove('hidden');$('ckRes').classList.remove('hidden');$('ckBar').classList.remove('hidden');$('ckBar').firstElementChild.style.width='0%';ckDraw();
      for(var i=0;i<ids.length&&!CKSTOP;i+=50){
        $('ckProg').textContent='Checking '+Math.min(i+50,ids.length)+' of '+ids.length+'...';
        var r=null; try{r=await net({action:'checkuids',uids:ids.slice(i,i+50)})}catch(e){$('ckErr').textContent='No internet, or no answer from the sheet';break}
        if(!r||!r.ok){$('ckErr').textContent=(r&&r.error)||'Check failed';break}
        CKL=CKL.concat(r.list); ckDraw(); $('ckBar').firstElementChild.style.width=Math.round(Math.min(i+50,ids.length)/ids.length*100)+'%';
      }
      $('ckBtn').disabled=false;$('ckStop').classList.add('hidden');$('ckProg').textContent=(CKSTOP?'Stopped':'Done')+', '+CKL.length+' checked';
    }
    function ckFilter(k){CKF=(CKF===k)?'':k;ckDraw()}
    function ckDraw(){
      var C={live:0,dead:0,unknown:0}; CKL.forEach(function(x){C[x.s]++});
      $('ckTiles').innerHTML=[['live','l'],['dead','d'],['unknown','u']].map(function(t){return '<button type="button" class="'+t[1]+(CKF===t[0]?' on':'')+'" onclick="ckFilter(\''+t[0]+'\')"><b>'+C[t[0]]+'</b><span>'+CKN[t[0]]+'</span></button>'}).join('');
      var rows=CKL.filter(function(x){return !CKF||x.s===CKF});
      $('ckOut').innerHTML=rows.length?rows.map(function(x){return '<div class="ckrow"><i class="ckdot '+x.s+'"></i><span style="flex:1">'+esc(x.u)+'</span><span style="color:var(--muted);font-size:12px">'+CKN[x.s]+'</span></div>'}).join(''):'<div class="empty">Nothing here.</div>';
      $('ckCopyLbl').textContent=CKF?CKN[CKF]+' ('+C[CKF]+')':'all with status';
    }
    function ckList(){return CKL.filter(function(x){return !CKF||x.s===CKF}).map(function(x){return CKF?x.u:x.u+'  '+CKN[x.s].toUpperCase()})}
    function ckCopy(){var a=ckList();a.length?copyText(a.join('\n')):toast('Nothing to copy')}
    function ckSave(){var a=ckList();a.length?saveTxt(a.join('\n'),'uid_check'):toast('Nothing to save')}
    function ckRetry(){var a=CKL.filter(function(x){return x.s==='unknown'}).map(function(x){return x.u});if(!a.length){toast('No unknown IDs');return}$('ckTxt').value=a.join('\n');ckCnt();ckRun()}
</script>
<script>
    /* ===== v16: two results only (Live / Dead) ===== */
    var CKL=[],CKU=[],CKSTOP=0,CKERR=0,CKTOT=1,CKN={live:'Live',dead:'Dead'},CKF='';
    var CKW={photo:'real photo',notfound:'not found',gone:'page unavailable',open:'no photo, page opens',unver:'no photo, not verified'};
    async function ckBatch(ids){
      var bad=[];
      for(var i=0;i<ids.length&&!CKSTOP;i+=50){
        $('ckProg').textContent='Checking '+Math.min(CKL.length+bad.length+50,CKTOT)+' of '+CKTOT+'...';
        var r=null; try{r=await net({action:'checkuids',uids:ids.slice(i,i+50)})}catch(e){CKERR=1;$('ckErr').textContent='No internet, or no answer from the sheet';return bad.concat(ids.slice(i))}
        if(!r||!r.ok){CKERR=1;var m=(r&&r.error)||'Check failed';if(/Unknown action/i.test(m))m='Your Google Sheet script is old and has no UID checker. Open Apps Script, paste the latest Code.gs, then Deploy, Manage deployments, Edit, New version, Deploy.';$('ckErr').textContent=m;return bad.concat(ids.slice(i))}
        r.list.forEach(function(x){if(x.s==='unknown')bad.push(x.u);else CKL.push(x)});
        ckDraw(); $('ckBar').firstElementChild.style.width=Math.round(CKL.length/CKTOT*100)+'%';
      }
      return bad;
    }
    async function ckRun(retryOnly){
      var ids=retryOnly===true?CKU.slice():parseUidList($('ckTxt').value).slice(0,2000); $('ckErr').textContent='';
      if(!ids.length){$('ckErr').textContent='Paste at least one UID';return}
      if(retryOnly!==true){CKL=[];CKU=[];CKF=''} CKTOT=CKL.length+ids.length;CKSTOP=0;CKERR=0;
      $('ckBtn').disabled=true;$('ckStop').classList.remove('hidden');$('ckRes').classList.remove('hidden');$('ckBar').classList.remove('hidden');ckDraw();
      var left=ids, waits=[0,4000,8000,12000];
      for(var k=0;k<waits.length&&left.length&&!CKSTOP&&!CKERR;k++){
        if(k>0){$('ckProg').textContent='Retrying '+left.length+' that Facebook did not answer...';await new Promise(function(r){setTimeout(r,waits[k])})}
        left=await ckBatch(left);
      }
      CKU=left; ckDraw();
      $('ckBtn').disabled=false;$('ckStop').classList.add('hidden');$('ckProg').textContent=(CKSTOP?'Stopped':'Done')+', '+CKL.length+' checked';
    }
    function ckFilter(k){CKF=(CKF===k)?'':k;ckDraw()}
    function ckDraw(){
      var C={live:0,dead:0}; CKL.forEach(function(x){C[x.s]++});
      $('ckTiles').innerHTML=[['live','l'],['dead','d']].map(function(t){return '<button type="button" class="'+t[1]+(CKF===t[0]?' on':'')+'" onclick="ckFilter(\''+t[0]+'\')"><b>'+C[t[0]]+'</b><span>'+CKN[t[0]]+'</span></button>'}).join('');
      var w=$('ckWarn'); w.classList.toggle('hidden',!CKU.length);
      w.innerHTML=CKU.length?'<span>'+CKU.length+(CKERR?' not checked, see the error above.':' could not be checked (Facebook did not answer).')+'</span><button type="button" class="btn sm" onclick="ckRetry()">Recheck</button>':'';
      var rows=CKL.filter(function(x){return !CKF||x.s===CKF});
      $('ckOut').innerHTML=rows.length?rows.map(function(x){return '<div class="ckrow"><i class="ckdot '+x.s+'"></i><span style="flex:1">'+esc(x.u)+'</span><small>'+esc(CKW[x.w]||'')+'</small></div>'}).join(''):'<div class="empty">Nothing here.</div>';
      $('ckCopyLbl').textContent=CKF?CKN[CKF]+' ('+C[CKF]+')':'all with status';
    }
    function ckRetry(){if(!CKU.length){toast('Nothing to recheck');return}ckRun(true)}
    async function ckRemoveDead(){
      var a=CKL.filter(function(x){return x.s==='dead'}).map(function(x){return x.u});
      if(!a.length){toast('No dead IDs');return}
      if(!(await ask('Move '+a.length+' dead ID(s) to Bad and remove them from stock? Dead means not found or page unavailable. IDs already sold are not touched.',{title:'Remove dead IDs?',ok:'Remove',danger:true})))return;
      var r=await run({action:'markbad',uids:a}); if(!r)return;
      var n=r.removed+r.removedUsed; toast(n+' moved to Bad'+(a.length>n?', '+(a.length-n)+' were not in stock':'')); renderStats(r.stats);
    }
</script>
<script>
/* ===== v16: Used IDs work exactly like main IDs (IDs / passwords / 2FA / cookies copy, same Add form) ===== */
function uPrep(h){
  var uids=[];(h.lines||[]).forEach(function(ln,i){var k=ln.indexOf('|'),u=(k<0?ln:ln.slice(0,k)).trim(),p=k<0?'':ln.slice(k+1);if(!u)return;uids.push(u);if(p)UP[u]=p;var f=(h.fl||[])[i];if(f)UF[u]=f});
  h.uids=uids;return h;
}
async function usedLoad(){
  var a=await run({action:'usedstats'}); if(a)uStatsDraw(a.ustats);
  var r=await run({action:'usedorders',month:($('uMonth')||{}).value||''}); if(!r)return; UL=r.orders.map(uPrep); uDraw();
}
function uRow(i){var h=UL[i];return{order:h.order,ts:h.ts,date:h.date,customer:h.customer,qty:h.uids.length,rate:h.rate,amount:h.amount,uids:h.uids,mode:'Normal',status:h.status,used:true}}
async function usedSell(){
  $('uSellErr').textContent=''; var customer=$('uCust').value.trim(), b=$('uSellBtn'); b.disabled=true;
  var r=await run(Object.assign({action:'usedsell',customer:customer,qty:$('uQty').value,rate:$('uRate').value,mode:UM,freshN:($('uMixN')||{}).value},USEL),'uSellErr');
  b.disabled=false; if(!r)return;
  Object.assign(UP,r.pw||{}); Object.assign(UF,r.fl||{}); Object.assign(XC,r.x||{});
  LASTIDS=r.uids.slice(); LAST=LASTIDS.map(fmt); LASTNAME=customer; LASTMISS=[];
  $('pwBar').classList.add('hidden');
  $('resTitle').textContent=r.uids.length+' used IDs for '+customer+(r.amount?' ('+money(r.amount)+')':'')+', Order #'+r.order;
  $('resMeta').innerHTML=kv('Customer',esc(customer))+kv('Order','#'+r.order)+kv('Quantity',money(r.uids.length)+' IDs')+kv('Total',r.amount?money(r.amount):'-')+kv('Which IDs',UM==='fresh'?'Fresh (newest)':'Normal (oldest first)')+kv('Stock','Used stock');
  $('uids').textContent=LAST.join('\n'); drawResPw(); showModal('resModal'); $('lastBtn').classList.remove('hidden');
  uStatsDraw(r.ustats); $('uCust').value=''; $('uQty').value=''; usedLoad();
}
async function uCopy(i){var u=UL[i].uids;await ensureX(u);copyText(lines(u))}
async function uSave(i){var u=UL[i].uids;await ensureX(u);saveTxt(lines(u),UL[i].customer+'_used'+UL[i].order)}
async function uShare(i){var u=UL[i].uids;await ensureX(u);shareText(lines(u))}
function uView(i){openOrder(uRow(i))}
async function uUndo(o,fromModal){
  if(!(await ask('Undo used order #'+o+'? Its IDs go back to the Used stock.',{title:'Undo order?',ok:'Undo order',danger:true})))return;
  var r=await run({action:'usedundo',order:o}); if(r){toast('Order #'+o+' undone');if(fromModal)closeModal();usedLoad()}
}
function odUndoBtn(){if(OD&&OD.used)uUndo(OD.order,true);else undo(OD.order,true)}
function uDraw(){
  var box=$('uList'), q=($('uQ')?$('uQ').value:'').trim().toLowerCase(), rows=[];
  UL.forEach(function(h,i){if(!q||String(h.customer).toLowerCase().indexOf(q)>=0)rows.push([h,i])});
  if(!rows.length){box.innerHTML='<div class="empty">'+(UL.length?'No order matches.':'No used orders yet.')+'</div>';return}
  box.innerHTML=rows.map(function(p){var h=p[0],i=p[1];return '<div class="h-item'+(h.status==='Undone'?' undone':'')+'"><div class="who clk" onclick="uView('+i+')"><b>'+esc(h.customer)+' <span class="tag">Used</span>'+dpTag(h.uids)+'</b><span>Order #'+h.order+', '+esc(h.date)+(h.amount?', '+money(h.amount):'')+(h.status==='Undone'?', undone':'')+'</span></div><span class="qty">'+h.qty+'</span><button class="btn sm" onclick="uView('+i+')">'+ic('eye')+'View</button><button class="btn sm ghost" onclick="uCopy('+i+')">'+ic('copy')+'Copy</button><button class="btn sm ghost" onclick="uSave('+i+')">'+ic('down')+'.txt</button><button class="btn sm ghost" onclick="uShare('+i+')">'+ic('share')+'Share</button><button class="btn sm ghost" onclick="uWa('+i+')">'+ic('share')+'WhatsApp</button>'+(h.status==='Undone'?'':'<button class="btn sm ghost" onclick="uUndo('+h.order+')">'+ic('undo')+'Undo</button>')+'</div>'}).join('');
}
(function(){var o=window.openOrder;window.openOrder=async function(a,b){await o(a,b);var _g=document.querySelector('#odRetBox .btn.ghost'),_p=document.querySelector('#odRetBox .btn:not(.ghost)');if(_g)_g.style.display=(a&&a.used)?'none':'';if(_p)_p.textContent=(a&&a.used)?'Return to Used stock':'Return to stock'}})();
</script>
<script>
/* ===== v16: Used sell filters (Names type, Gender, DP, Page, 2FA, Cookies) same as main Sell ===== */
var USEL={ty:'',ge:'',dp:'',pg:'',fa:'',fk:''}, UG={};
function uMatch(key,s){var p=key.split('.'),c=p[0]||'XX',f=p[1]||'';if(s.ty&&c[0]!==s.ty)return false;if(s.ge&&c[1]!==s.ge)return false;var M={dp:'D',pg:'P',fa:'A',fk:'K'};for(var k in M){var v=s[k],h=f.indexOf(M[k])>=0;if((v==='y'&&!h)||(v==='n'&&h))return false}return true}
function uCount(s){var n=0;for(var k in UG)if(uMatch(k,s))n+=UG[k];return n}
function uSelSet(f,v){USEL[f]=v;drawUsedSel()}
function drawUsedSel(){
  var box=$('uSel'); if(!box)return;
  var none={ty:'',ge:'',dp:'',pg:'',fa:'',fk:''}, yn=[['','Any'],['y','With'],['n','Without']];
  var defs=[['ty','Names type',[['','Any']].concat(TYPES)],['ge','Gender',[['','Any']].concat(GENS)],['dp','Profile photo (DP)',[['','All'],['y','With DP'],['n','Without DP']]],['pg','Page',yn],['fa','2FA',yn],['fk','Cookies',yn]];
  var h='';
  defs.forEach(function(d){
    var f=d[0], opts=d[2].filter(function(o){if(o[0]===''||o[0]===USEL[f])return true;var t=Object.assign({},none);t[f]=o[0];return uCount(t)>0});
    if(opts.length<3&&!USEL[f])return;
    h+='<div class="field"><label>'+d[1]+'</label><div class="opts">'+opts.map(function(o){var t=Object.assign({},USEL);t[f]=o[0];var n=uCount(t);return '<button type="button" class="opt'+(o[0]===USEL[f]?' on':'')+(n===0?' zero':'')+'" onclick="uSelSet(\''+f+'\',\''+o[0]+'\')">'+o[1]+'<small>'+money(n)+'</small></button>'}).join('')+'</div></div>';
  });
  box.innerHTML=h?'<div class="cmp">'+h+'</div>':'';
  var act=false;for(var k in USEL)if(USEL[k])act=true;
  var i=$('uSelInfo'); if(i)i.textContent=money(uCount(USEL))+' used IDs available'+(act?' in this selection':'');
}
(function(){var o=uStatsDraw;uStatsDraw=function(s){o(s);if(s&&s.groups){UG=s.groups;drawUsedSel()}}})();
</script>
<style>
/* ===== v17: compact Settings (collapsible cards) ===== */
[data-tab=sec].stack{gap:10px}
.setsum{grid-template-columns:repeat(4,minmax(0,1fr));gap:8px}
.setsum>div{padding:8px 10px;border-radius:12px}
.setsum span{font-size:10px}
.setsum b{font-size:13px;margin-top:1px}
@media(max-width:560px){.setsum{grid-template-columns:repeat(2,minmax(0,1fr))}}
.setsec{margin:6px 4px -4px;font-size:10.5px}
.setcard .sethead{padding:12px 14px 0;gap:10px;align-items:center}
.setcard .seticon{width:34px;height:34px;border-radius:10px;box-shadow:none}
.setcard .seticon .ic{width:17px;height:17px}
.setcard .sethead h3{font-size:14.5px}
.setcard .sethead .sub{font-size:11.5px;margin:1px 0 0;line-height:1.35}
.setcard .setbody{padding:10px 14px 14px}
.setcard .swlist{padding-top:4px}
.setcard .swrow{padding:9px 0;gap:12px}
.setcard .swrow b{font-size:13.5px}
.setcard .swrow small{font-size:11.5px;margin-top:1px}
.setcard .field{margin-bottom:8px}
.setcard .hint{margin:-2px 0 10px;font-size:11.5px}
.setcard .btn{padding:10px 14px;font-size:13.5px}
.setcard .sg button{padding:6px 8px;font-size:12px}
.setcard.cz .sethead{cursor:pointer;position:relative;padding:12px 40px 12px 14px;-webkit-user-select:none;user-select:none}
.setcard.cz .sethead::after{content:"";position:absolute;right:16px;top:50%;width:7px;height:7px;border-right:2px solid var(--muted);border-bottom:2px solid var(--muted);transform:translateY(-75%) rotate(-135deg);transition:transform .2s}
.setcard.cz.shut .sethead::after{transform:translateY(-75%) rotate(45deg)}
.setcard.cz:not(.shut) .sethead{padding-bottom:0}
.setcard.cz.shut .setbody,.setcard.cz.shut .sethead .sub{display:none}
.setcard.cz .sethead:focus-visible{outline:2px solid var(--brand);outline-offset:-2px;border-radius:14px}
.mrow{display:flex;gap:8px;align-items:flex-end;margin:0 0 10px}
.mrow .field{margin:0;flex:1;max-width:220px}
#monthCard tr.clk:hover td{background:var(--brand-soft)}
#monthCard .cgrid th,#monthCard .cgrid td{white-space:nowrap}
</style>
<script>
/* ===== v17: monthly data (Orders, Customers, Used orders, Money), Used dashboard, compact Settings ===== */
function monthRange(s){var p=String(s).split('-');return [new Date(+p[0],+p[1]-1,1).getTime(),new Date(+p[0],+p[1],1).getTime()]}
function ordMonth(v){
  if(!v){$('fFrom').value='';$('fTo').value='';loadHistory();return}
  var p=v.split('-'),last=new Date(+p[0],+p[1],0).getDate();
  $('fFrom').value=v+'-01';$('fTo').value=v+'-'+(last<10?'0':'')+last;loadHistory();
}
(function(){var o=ordRange;ordRange=function(k){var m=$('fMonth');if(m)m.value='';o(k)}})();
function monthGo(m){showTab('orders');$('fMonth').value=m;ordMonth(m)}

/* --- Used dashboard (same as the Sell dashboard) --- */
function uDashDraw(s){
  if(!s)return;
  var set=function(i,v){var e=$(i);if(e)e.textContent=money(v||0)};
  var tot=(s.available||0)+(s.sold||0), pc=tot?Math.round((s.available||0)/tot*100):0;
  set('uAvH',s.available);set('uTotH',tot);set('uDToday',s.today);set('uDMonth',s.month);set('uDSold',s.sold);
  set('uEToday',s.earnToday);set('uEMonth',s.earnMonth);set('uEAll',s.earn);
  var k=$('uKMain'); if(k)k.classList.toggle('low',(s.available||0)<LOW);
  var g=$('uGauge'); if(g){g.style.setProperty('--pc',pc);$('uGaugePc').textContent=pc+'%'}
  var b=$('uHeroBar'); if(b)b.style.width=pc+'%';
  if(s.last7){var mx=Math.max.apply(null,s.last7.map(function(x){return x.n}).concat(1));
    $('uChart').innerHTML=s.last7.map(function(x){return '<div class="bar"><em>'+x.n+'</em><i style="height:'+Math.round(x.n/mx*110)+'px"></i>'+x.l+'</div>'}).join('')}
  if(s.groups){
    var cD={},cN={},nD=0,nN=0;
    Object.keys(s.groups).forEach(function(k){var p=k.split('.'),c=p[0]||'XX',f=p[1]||'',n=s.groups[k];if(f.indexOf('D')>=0){cD[c]=(cD[c]||0)+n;nD+=n}else{cN[c]=(cN[c]||0)+n;nN+=n}});
    var grid=function(c){return '<table class="cgrid"><tr><th></th>'+GENS.map(function(g){return '<th>'+g[1]+'</th>'}).join('')+'<th>Total</th></tr>'+TYPES.map(function(t){return '<tr><td>'+t[1]+'</td>'+GENS.map(function(g){var n=c[t[0]+g[0]]||0;return '<td class="'+(n?'':'z')+'">'+n+'</td>'}).join('')+'<td><b>'+cc(c,t[0],'')+'</b></td></tr>'}).join('')+'<tr><td>All</td>'+GENS.map(function(g){return '<td><b>'+cc(c,'',g[0])+'</b></td>'}).join('')+'<td><b>'+cc(c,'','')+'</b></td></tr></table>'};
    $('uCgrid').innerHTML=nD?'<div class="cgh dp">With DP <span>'+money(nD)+'</span></div>'+grid(cD)+'<div class="cgh">Without DP <span>'+money(nN)+'</span></div>'+grid(cN):grid(cN);
  }
}
(function(){var o=uStatsDraw;uStatsDraw=function(s){o(s);uDashDraw(s)}})();

/* --- Monthly report in Money --- */
var MO=[];
async function loadMonths(){
  var r=await run({action:'months'}); if(!r)return; MO=r.list||[];
  var old=$('monthCard'); if(old)old.remove();
  var box=$('moneyBox'); if(!box||!MO.length)return;
  var rows=MO.map(function(m){return '<tr class="clk" onclick="monthGo(\''+m.month+'\')"><td>'+esc(m.label)+'</td><td>'+money(m.ids)+'</td><td>'+money(m.earn)+'</td><td>'+money(m.uids)+'</td><td>'+money(m.uearn)+'</td><td><b style="color:'+(m.profit>=0?'var(--ok)':'var(--bad)')+'">'+money(m.profit)+'</b></td></tr>'}).join('');
  var sec=document.createElement('section'); sec.className='card'; sec.id='monthCard';
  sec.innerHTML='<h3>Monthly report</h3><p class="sub">Every month on its own: main IDs, used IDs, earned and profit. Tap a month to open its orders.</p><div style="overflow-x:auto"><table class="cgrid"><tr><th></th><th>IDs</th><th>Earned</th><th>Used IDs</th><th>Used earned</th><th>Profit</th></tr>'+rows+'</table></div><div class="acts" style="margin-top:12px"><button class="btn sm ghost" onclick="monthsCsv()">'+ic('down')+'CSV</button><button class="btn sm ghost" onclick="monthsPdf()">'+ic('down')+'PDF</button></div>';
  box.insertBefore(sec,box.children[1]||null);
}
function monthsCsv(){
  var q=function(v){return '"'+String(v==null?'':v).replace(/"/g,'""')+'"'};
  saveFile('monthly_report.csv','\ufeff'+['Month,Orders,Customers,IDs sold,Earned,Used orders,Used IDs sold,Used earned,Profit,Udhaar given,Payments received'].concat(MO.map(function(m){return [m.label,m.orders,m.customers,m.ids,m.earn,m.uorders,m.uids,m.uearn,m.profit,m.due,m.paid].map(q).join(',')})).join('\n'),'text/csv');
}
(function(){var o=moneyDraw;moneyDraw=function(){o();loadMonths()}})();

/* --- Settings: collapsible cards (Security and App updates stay open) --- */
(function(){
  document.querySelectorAll('[data-tab=sec] .setcard').forEach(function(c){
    var h=c.querySelector('.sethead'); if(!h||c.__cz)return; c.__cz=1; c.classList.add('cz');
    if(c.id!=='secCard'&&c.id!=='updCard')c.classList.add('shut');
    h.setAttribute('role','button');h.setAttribute('tabindex','0');h.setAttribute('aria-expanded',c.classList.contains('shut')?'false':'true');
    var tg=function(){c.classList.toggle('shut');h.setAttribute('aria-expanded',c.classList.contains('shut')?'false':'true')};
    h.addEventListener('click',tg);
    h.addEventListener('keydown',function(e){if(e.key==='Enter'||e.key===' '){e.preventDefault();tg()}});
  });
})();
</script>
<script>
/* ===== v18: Used IDs have the same features as Sell (names, rate, same-again, chips, last IDs, filters, return, replace, search) ===== */
var ULAST=null, UNAMES=[], UAUTO='', CSRC='main', RETSRC='main';
function uNameList(){var seen={},out=[],add=function(n){n=String(n||'').trim();var k=n.toLowerCase();if(n&&!seen[k]){seen[k]=1;out.push(n)}};UL.forEach(function(x){add(x.customer)});allNames().forEach(add);return out}
function uLastOrder(n){n=String(n||'').trim().toLowerCase();if(!n)return null;for(var i=0;i<UL.length;i++){var x=UL[i];if(x.status!=='Undone'&&String(x.customer).trim().toLowerCase()===n)return x}return null}
function uFillRate(){var b=uLastOrder($('uCust').value),r=$('uRate');if(b&&Number(b.rate)>0&&(r.value===''||r.value===UAUTO)){r.value=b.rate;UAUTO=String(b.rate);uUpdTot()}}
function uRepHint(){
  var el=$('uRepHint');if(!el)return;var b=uLastOrder($('uCust').value);
  if(!b){el.classList.add('hidden');return}
  el.classList.remove('hidden');
  el.innerHTML='<span>Last used order: <b>'+money(b.qty)+' IDs</b>'+(Number(b.rate)?' at <b>'+money(b.rate)+'</b>':'')+', '+ago(b.ts)+'</span><button type="button" class="mini" onclick="uRepeat()">Same again</button>';
  el.__q=b.qty;el.__r=b.rate;
}
function uRepeat(){var el=$('uRepHint');if(!el||el.__q==null)return;$('uQty').value=el.__q;if(Number(el.__r)){$('uRate').value=el.__r;UAUTO=String(el.__r)}uUpdTot();$('uQty').focus()}
function uDrawNames(){
  var dd=$('uNameDd');if(!dd)return;
  try{uFillRate()}catch(x){}try{uRepHint()}catch(x){}
  var q=($('uCust').value||'').trim().toLowerCase();
  if(!q||document.activeElement!==$('uCust')){UNAMES=[];dd.classList.add('hidden');return}
  var st=[],has=[];uNameList().forEach(function(n){var l=n.toLowerCase();if(l===q)return;if(l.indexOf(q)===0)st.push(n);else if(l.split(/\s+/).some(function(w){return w.indexOf(q)===0}))has.push(n)});
  UNAMES=st.concat(has).slice(0,30);
  if(!UNAMES.length){dd.classList.add('hidden');return}
  dd.innerHTML=UNAMES.map(function(n,i){return '<button type="button" class="ddi" role="option" onmousedown="event.preventDefault()" onclick="uPickName('+i+')">'+esc(n)+'</button>'}).join('');
  dd.scrollTop=0;dd.classList.remove('hidden');
}
function uHideDd(){var d=$('uNameDd');if(d)setTimeout(function(){d.classList.add('hidden')},120)}
function uPickName(i){$('uCust').value=UNAMES[i]||'';UNAMES=[];$('uNameDd').classList.add('hidden');try{uFillRate()}catch(x){}try{uRepHint()}catch(x){}$('uQty').focus()}
function uUpdTot(){
  var q=Number($('uQty').value),r=Number($('uRate').value);$('uTot').textContent=(q&&r)?'Total '+money(q*r):'';
  var el=$('uSumLine');if(!el)return;var av=uCount(USEL);
  document.querySelectorAll('[data-uq]').forEach(function(b){b.classList.toggle('on',Number(b.dataset.uq)===q)});
  el.className='sumline'+(q>av?' bad':'');
  el.textContent=q?(q>av?'Only '+money(av)+' available in this selection':money(q)+' used IDs \u00b7 '+(UM==='fresh'?'Fresh':UM==='mix'?'Mix':'Oldest first')):'';
  try{localStorage.setItem('uvusell',JSON.stringify({m:UM,r:$('uRate').value}))}catch(e){}
}
function uSetQty(n){$('uQty').value=n<0?uCount(USEL):n;uUpdTot()}
(function(){var o=drawUsedSel;drawUsedSel=function(){o();uUpdTot()}})();
(function(){var o=uSetMode;uSetMode=function(m){o(m);uUpdTot()}})();
function uRenderRes(){
  var L=ULAST;if(!L)return;
  LASTIDS=L.uids.slice();LAST=LASTIDS.map(fmt);LASTNAME=L.customer;LASTMISS=[];
  $('pwBar').classList.add('hidden');
  var s=JSON.parse(L.sel||'{}');
  $('resTitle').textContent=L.uids.length+' used IDs for '+L.customer+(selActive(s)?' ['+selFull(s)+']':'')+(L.amount?' ('+money(L.amount)+')':'')+', Order #'+L.order;
  $('resMeta').innerHTML=kv('Customer',esc(L.customer))+kv('Order','#'+L.order)+kv('Quantity',money(L.uids.length)+' IDs')+kv('Total',L.amount?money(L.amount):'-')+kv('Which IDs',modeText(L.mode,L.freshN))+kv('Category',selActive(s)?esc(selFull(s)):'Any')+kv('Stock','Used stock');
  $('uids').textContent=LAST.join('\n');drawResPw();showModal('resModal');
}
function uShowLast(){uRenderRes()}
async function usedSell(){
  var customer=$('uCust').value.trim(),c0=customer.toLowerCase(),q0=Number($('uQty').value);
  if(c0&&q0&&UL.some(function(x){return x.status!=='Undone'&&String(x.customer).trim().toLowerCase()===c0&&Number(x.qty)===q0&&Date.now()-Number(x.ts||0)<120000})&&!(await ask('The same used order ('+q0+' IDs) was just given to this customer. Give again?',{title:'Same order again?',ok:'Give again'})))return;
  $('uSellErr').textContent='';var b=$('uSellBtn');b.disabled=true;b.classList.add('loading');b.innerHTML='<span class="bspin"></span><span>Getting your IDs\u2026</span>';
  var r=await run(Object.assign({action:'usedsell',customer:customer,qty:$('uQty').value,rate:$('uRate').value,mode:UM,freshN:($('uMixN')||{}).value},USEL),'uSellErr');
  b.disabled=false;b.classList.remove('loading');b.textContent='Get used IDs';
  if(!r)return;
  saveName(customer);
  Object.assign(UP,r.pw||{});Object.assign(UF,r.fl||{});Object.assign(XC,r.x||{});
  ULAST={uids:r.uids.slice(),customer:customer,order:r.order,amount:r.amount,mode:UM,freshN:Number(($('uMixN')||{}).value)||0,sel:JSON.stringify(USEL)};
  uRenderRes();$('lastBtn').classList.add('hidden');$('uLastBtn').classList.remove('hidden');
  uStatsDraw(r.ustats);$('uCust').value='';$('uQty').value='';uUpdTot();usedLoad();
  if(r.ustats&&r.ustats.available<LOW)toast('Low used stock: only '+r.ustats.available+' IDs left');
}
['uQty','uRate'].forEach(function(i){$(i).addEventListener('keydown',function(e){if(e.key==='Enter'){e.preventDefault();usedSell()}})});
(function(){var s=window.showTab;window.showTab=function(t){s(t);if(t==='used'){try{var o=JSON.parse(localStorage.getItem('uvusell')||'{}');if(o.m)uSetMode(o.m);if(o.r&&!$('uRate').value)$('uRate').value=o.r}catch(e){}uUpdTot()}}})();

/* --- Used orders: date range, quick chips, summary, CSV --- */
function uFiltered(){
  var q=($('uQ').value||'').trim().toLowerCase(),f=$('uFrom').value?new Date($('uFrom').value+'T00:00:00').getTime():0,t=$('uTo').value?new Date($('uTo').value+'T23:59:59').getTime():Infinity,rows=[];
  UL.forEach(function(h,i){var ts=Number(h.ts)||0;if(q&&String(h.customer).toLowerCase().indexOf(q)<0)return;if(f&&ts<f)return;if(ts>t)return;rows.push([h,i])});
  return rows;
}
function uDraw(){
  var box=$('uList'),rows=uFiltered(),ok=rows.filter(function(p){return p[0].status!=='Undone'}),n=0,a=0;
  ok.forEach(function(p){n+=Number(p[0].qty)||0;a+=Number(p[0].amount)||0});
  $('uSum').textContent=ok.length?money(ok.length)+' orders, '+money(n)+' IDs'+(a?', earned '+money(a):''):'';
  if(!rows.length){box.innerHTML='<div class="empty">'+(UL.length?'No order matches.':'No used orders yet.')+'</div>';return}
  box.innerHTML=rows.map(function(p){var h=p[0],i=p[1];return '<div class="h-item'+(h.status==='Undone'?' undone':'')+'"><div class="who clk" onclick="uView('+i+')"><b>'+esc(h.customer)+' <span class="tag">Used</span>'+dpTag(h.uids)+'</b><span>Order #'+h.order+', '+esc(h.date)+(h.amount?', '+money(h.amount):'')+(h.status==='Undone'?', undone':'')+'</span></div><span class="qty">'+h.qty+'</span><button class="btn sm" onclick="uView('+i+')">'+ic('eye')+'View</button><button class="btn sm ghost" onclick="uCopy('+i+')">'+ic('copy')+'Copy</button><button class="btn sm ghost" onclick="uSave('+i+')">'+ic('down')+'.txt</button><button class="btn sm ghost" onclick="uShare('+i+')">'+ic('share')+'Share</button><button class="btn sm ghost" onclick="uWa('+i+')">'+ic('share')+'WhatsApp</button>'+(h.status==='Undone'?'':'<button class="btn sm ghost" onclick="uUndo('+h.order+')">'+ic('undo')+'Undo</button>')+'</div>'}).join('');
}
function uRange(k){
  var d2=function(d){return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0')},t=new Date(),y=new Date(t);y.setDate(y.getDate()-1);
  var f='',to='';
  if(k==='today'){f=to=d2(t)}else if(k==='yday'){f=to=d2(y)}else if(k==='week'){var w=new Date(t);w.setDate(w.getDate()-6);f=d2(w);to=d2(t)}else if(k==='month'){f=d2(new Date(t.getFullYear(),t.getMonth(),1));to=d2(t)}
  $('uFrom').value=f;$('uTo').value=to;if(k==='all'){$('uQ').value=''}uDraw();
}
function uCsv(){
  var rows=uFiltered();if(!rows.length){toast('No used orders to export');return}
  var q=function(v){return '"'+String(v==null?'':v).replace(/"/g,'""')+'"'},lite=function(u){return UP[u]?u+'|'+UP[u]:u};
  saveFile('used-orders.csv','\ufeff'+['Order,Date,Customer,Qty,Rate,Amount,Status,UIDs'].concat(rows.map(function(p){var h=p[0];return [h.order,h.date,h.customer,h.qty,h.rate,h.amount,h.status,h.uids.map(lite).join(' ')].map(q).join(',')})).join('\n'),'text/csv');
}

/* --- Return some IDs from a used order --- */
(function(){var o=odRetGo;odRetGo=async function(toUsed){
  if(!(OD&&OD.used))return o(toUsed);
  var ids=odRetSel();if(!ids.length){toast('Select at least one ID');return}
  if(!(await ask('Return '+ids.length+' ID(s) to the Used stock? They leave this order and the amount is reduced.',{title:'Return IDs?',ok:'Return',danger:true})))return;
  var r=await run({action:'usedreturn',uids:ids});if(!r)return;
  toast((r.done||[]).length+' IDs returned to Used stock');uStatsDraw(r.ustats);closeModal();usedLoad();
}})();

/* --- Customers: Main / Used / All --- */
function cSrc(v){CSRC=v;document.querySelectorAll('#cSrc button').forEach(function(b){b.classList.toggle('on',b.dataset.v===v)});loadCust()}
(function(){var o=custOrders;custOrders=function(n){if(CSRC==='used'){showTab('used');$('uQ').value=n;uDraw();return}o(n)}})();

/* --- Returns & Replace for Used IDs --- */
function setRetSrc(v){RETSRC=v;document.querySelectorAll('#retSrc button').forEach(function(b){b.classList.toggle('on',b.dataset.v===v)});setRet(RETM)}
(function(){var o=setRet;setRet=function(m){o(m);if(RETSRC==='used')$('retSub').textContent=m==='return'?'A customer gave used IDs back? Paste them here. They leave the used order and go back to the top of the Used stock. The order amount is reduced.':'Used IDs that do not log in? Paste them here. Each one is marked Bad and the customer gets a new ID from the Used stock (same category first).'}})();

/* --- UID search also finds Used IDs --- */
async function uViewOrder(o,u){
  var r=await run({action:'usedorders'});if(!r)return;UL=r.orders.map(uPrep);
  var h=UL.find(function(x){return String(x.order)===String(o)});if(!h){toast('Order not found');return}
  openOrder({order:h.order,date:h.date,customer:h.customer,qty:h.uids.length,rate:h.rate,amount:h.amount,uids:h.uids,mode:'Normal',status:h.status,used:true},u);
}
async function uReplaceFound(){
  var uid=$('fUid').value.trim();
  if(!(await ask('Mark this used ID as bad and give the customer a new one?',{title:'Mark as bad?',ok:'Replace ID',danger:true})))return;
  var r=await run({action:'usedreplace',uids:[uid]});if(!r)return;
  Object.assign(UP,r.pw||{});Object.assign(UF,r.fl||{});
  var d=(r.done||[])[0];if(!d){toast((r.noStock||[]).length?'No used stock left':'Not found in used orders');return}
  $('fRes').innerHTML='<b>Replaced</b><br>New ID for '+esc(d.customer)+' (Order #'+d.order+'):<div class="uids" id="newU" style="margin-top:8px">'+esc(fmt(d.nu))+'</div><br><button class="btn sm" onclick="copyText($(\'newU\').textContent)">'+ic('copy')+'Copy</button>';
  uStatsDraw(r.ustats);
}
(function(){var o=findUid;findUid=async function(){
  var uid=$('fUid').value.trim(),box=$('fRes');if(!uid)return o();
  var r=await run({action:'find',uid:uid});if(!r)return;
  if(r.where!=='used'&&r.where!=='usold')return o();
  var h;
  if(r.where==='used')h='<div class="fhead"><span class="tag ok">In Used stock</span><code>'+esc(uid)+'</code></div>This used ID is available and has not been given to any customer.<br>Password: <b>'+esc(r.pass||'none')+'</b>';
  else h='<div class="fhead"><span class="tag ok">Sold (Used)</span><code>'+esc(uid)+'</code></div><div class="kv">'+kv('Given to',esc(r.customer))+kv('Date &amp; time',esc(r.date))+kv('Order #',esc(r.order))+kv('Password',esc(r.pass||'none'))+'</div><div class="facts"><button class="btn sm" data-o="'+esc(r.order)+'" data-u="'+esc(uid)+'" onclick="uViewOrder(this.dataset.o,this.dataset.u)">'+ic('orders')+'View full order</button><button class="btn sm ghost" onclick="uReplaceFound()">'+ic('swap')+'Replace this ID</button></div>';
  box.innerHTML=h;box.classList.remove('hidden');
}})();

/* --- UID checker: load used stock, honest note about unverified IDs --- */
async function ckLoadUsed(){
  var r=await run({action:'usedlist'});if(!r)return;
  var a=(r.uids||[]).slice(0,2000);if(!a.length){toast('Used stock is empty');return}
  $('ckTxt').value=a.join('\n');ckCnt();toast(a.length+' used IDs loaded'+((r.uids||[]).length>2000?' (first 2000)':''));
}
(function(){var o=ckRun;ckRun=async function(x){await o(x);var nv=CKL.filter(function(y){return y.s==='live'&&y.w==='unver'}).length;if(nv&&!CKERR)$('ckProg').textContent+=' | '+nv+' Live are not verified (no photo and Facebook gave no clear answer)'}})();
</script>
<script>
/* ===== v19: receipts, udhaar reminder, auto UID check, category low alerts, bulk edit, PDF report, Used rates, staff activity ===== */
function waOpen(t){var u='https://wa.me/?text='+encodeURIComponent(t);try{if(window.Android&&Android.openUrl){Android.openUrl(u);return}}catch(e){}window.open(u,'_blank')}
function receiptText(o){return 'FB IDs Vault\nReceipt, Order #'+o.order+(o.used?' (Used)':'')+'\nCustomer: '+o.customer+'\nDate: '+o.date+'\nQuantity: '+o.qty+' IDs'+(Number(o.rate)?'\nRate: '+money(o.rate):'')+(Number(o.amount)?'\nTotal: '+money(o.amount):'')+'\nThank you!'}
function odReceipt(){shareText(receiptText(OD))}
function odWa(){waOpen(receiptText(OD))}

/* --- Udhaar reminder --- */
function remind(n,b){shareText('Assalam o Alaikum '+n+',\nAapka '+money(b)+' udhaar pending hai. Meherbani karke jald ada kar dein.\nShukriya - FB IDs Vault')}
function moneyExtras(){
  document.querySelectorAll('#moneyBox button[data-n]').forEach(function(b){
    if(b.__r||!MN)return;b.__r=1;var d=MN.dues.filter(function(x){return x.name===b.dataset.n})[0];if(!d||d.bal<=0)return;
    var r=document.createElement('button');r.className='btn sm ghost';r.textContent='Remind';r.onclick=function(){remind(d.name,d.bal)};b.after(r);
  });
  usedRatesCard();loadStaffCard();
}
(function(){var o=moneyDraw;moneyDraw=function(){o();moneyExtras()}})();

/* --- Used rate by category --- */
function usedRatesCard(){
  var old=$('uRateCard');if(old)old.remove();var box=$('moneyBox');if(!box)return;
  var R={};try{R=JSON.parse(localStorage.getItem('uvurates')||'{}')}catch(e){}
  var s=document.createElement('section');s.className='card';s.id='uRateCard';
  s.innerHTML='<h3>Rate by category (Used)</h3><p class="sub">When you pick Names type and Gender in Used sell, this rate fills in by itself. Saved on this device.</p><table class="cgrid"><tr><th></th>'+GENS.map(function(g){return '<th>'+g[1]+'</th>'}).join('')+'</tr>'+TYPES.map(function(t){return '<tr><td>'+t[1]+'</td>'+GENS.map(function(g){return '<td><input class="urt" data-k="'+t[0]+g[0]+'" type="number" inputmode="decimal" value="'+(R[t[0]+g[0]]||'')+'" style="padding:6px 4px;text-align:center"></td>'}).join('')+'</tr>'}).join('')+'</table><button class="btn sm" style="margin-top:12px" onclick="saveURates()">Save used rates</button>';
  box.appendChild(s);
}
function saveURates(){var R={};document.querySelectorAll('.urt').forEach(function(x){if(x.value!=='')R[x.dataset.k]=x.value});try{localStorage.setItem('uvurates',JSON.stringify(R))}catch(e){}toast('Used rates saved')}
function uRateFill(){
  var R={};try{R=JSON.parse(localStorage.getItem('uvurates')||'{}')}catch(e){}
  var k=(USEL.ty||'')+(USEL.ge||''),v=R[k],el=$('uRate');
  if(k.length===2&&v&&(el.value===''||el.value===UAUTO||el.dataset.rf==='1')){el.value=v;UAUTO=String(v);el.dataset.rf='1';uUpdTot()}
}
(function(){var o=drawUsedSel;drawUsedSel=function(){o();uRateFill()}})();
$('uRate').addEventListener('input',function(){this.dataset.rf=''});

/* --- Staff activity --- */
async function loadStaffCard(){
  var r=await run({action:'staffreport'});if(!r)return;
  var old=$('staffCard');if(old)old.remove();var box=$('moneyBox');if(!box)return;
  var P=r.per,row=function(k,l){var x=P[k];return '<tr><td>'+l+'</td><td>'+money(x.orders)+'</td><td>'+money(x.ids)+'</td><td>'+money(x.amount)+'</td></tr>'};
  var s=document.createElement('section');s.className='card';s.id='staffCard';
  s.innerHTML='<h3>Staff activity</h3><p class="sub">Everything sold with the Staff PIN (main and used).</p><table class="cgrid"><tr><th></th><th>Orders</th><th>IDs</th><th>Amount</th></tr>'+row('today','Today')+row('month','Month')+row('all','All')+'</table>'
   +(r.recent&&r.recent.length?'<p class="sub" style="margin:14px 0 6px">Recent staff actions</p>'+r.recent.map(function(x){return '<div class="sub" style="margin:2px 0">'+esc(x.time)+', '+esc(x.action)+': '+esc(x.detail)+'</div>'}).join(''):'<div class="empty">No staff activity yet.</div>');
  box.appendChild(s);
}

/* --- Monthly report as PDF (plain text PDF, ASCII only) --- */
function pdfFromLines(lines){
  var W=595,H=842,M=40,LH=13,per=Math.floor((H-2*M)/LH),pages=[];
  for(var i=0;i<lines.length;i+=per)pages.push(lines.slice(i,i+per));
  if(!pages.length)pages.push(['']);
  var esc2=function(s){return String(s).replace(/[^\x20-\x7e]/g,'?').replace(/\\/g,'\\\\').replace(/\(/g,'\\(').replace(/\)/g,'\\)')};
  var n=pages.length,kids=[],objs=[];for(i=0;i<n;i++)kids.push((4+2*i)+' 0 R');
  objs[1]='<< /Type /Catalog /Pages 2 0 R >>';objs[2]='<< /Type /Pages /Kids ['+kids.join(' ')+'] /Count '+n+' >>';objs[3]='<< /Type /Font /Subtype /Type1 /BaseFont /Courier >>';
  pages.forEach(function(ls,k){var c='BT /F1 10 Tf '+LH+' TL '+M+' '+(H-M)+' Td '+ls.map(function(l){return '('+esc2(l)+') Tj T*'}).join(' ')+' ET';
    objs[4+2*k]='<< /Type /Page /Parent 2 0 R /MediaBox [0 0 '+W+' '+H+'] /Resources << /Font << /F1 3 0 R >> >> /Contents '+(5+2*k)+' 0 R >>';
    objs[5+2*k]='<< /Length '+c.length+' >>\nstream\n'+c+'\nendstream'});
  var out='%PDF-1.4\n',offs=[];for(var j=1;j<objs.length;j++){offs[j]=out.length;out+=j+' 0 obj\n'+objs[j]+'\nendobj\n'}
  var x=out.length;out+='xref\n0 '+objs.length+'\n0000000000 65535 f \n';
  for(j=1;j<objs.length;j++)out+=String(offs[j]).padStart(10,'0')+' 00000 n \n';
  return out+'trailer\n<< /Size '+objs.length+' /Root 1 0 R >>\nstartxref\n'+x+'\n%%EOF';
}
function monthsPdf(){
  if(!MO.length){toast('No monthly data yet');return}
  var pad=function(s,n,r){s=String(s);return s.length>=n?s.slice(0,n):(r?' '.repeat(n-s.length)+s:s+' '.repeat(n-s.length))};
  var L=['FB IDs Vault - Monthly report','Generated '+new Date().toLocaleDateString('en-GB'),'',
    pad('Month',9)+pad('Orders',7,1)+pad('Cust',6,1)+pad('IDs',7,1)+pad('Earned',10,1)+pad('UsedIDs',8,1)+pad('UsedEarn',10,1)+pad('Profit',11,1),'-'.repeat(68)];
  var T={o:0,c:0,i:0,e:0,ui:0,ue:0,p:0};
  MO.forEach(function(m){L.push(pad(m.label,9)+pad(m.orders+m.uorders,7,1)+pad(m.customers,6,1)+pad(m.ids,7,1)+pad(money(m.earn),10,1)+pad(m.uids,8,1)+pad(money(m.uearn),10,1)+pad(money(m.profit),11,1));T.o+=m.orders+m.uorders;T.i+=m.ids;T.e+=m.earn;T.ui+=m.uids;T.ue+=m.uearn;T.p+=m.profit});
  L.push('-'.repeat(68));L.push(pad('TOTAL',9)+pad(T.o,7,1)+pad('',6)+pad(T.i,7,1)+pad(money(T.e),10,1)+pad(T.ui,8,1)+pad(money(T.ue),10,1)+pad(money(T.p),11,1));
  L.push('','Udhaar and payments','',pad('Month',9)+pad('Udhaar given',16,1)+pad('Payments in',16,1),'-'.repeat(41));
  MO.forEach(function(m){L.push(pad(m.label,9)+pad(money(m.due),16,1)+pad(money(m.paid),16,1))});
  saveFile('monthly_report.pdf',pdfFromLines(L),'application/pdf');
}

/* --- Bulk edit of existing IDs --- */
var RE={used:false,ty:'',ge:'',dp:'',pg:''};
function reSet(k,v){RE[k]=v;reDraw()}
function reDraw(){
  var o=function(arr,k){return arr.map(function(x){return '<button type="button" class="opt'+(RE[k]===x[0]?' on':'')+'" onclick="reSet(\''+k+'\',\''+x[0]+'\')">'+x[1]+'</button>'}).join('')};
  var keep=[['','Keep']],yn=[['','Keep'],['y','With'],['n','Without']];
  $('reStock').innerHTML=[[false,'Main stock'],[true,'Used stock']].map(function(x){return '<button type="button" class="opt'+(RE.used===x[0]?' on':'')+'" onclick="reSet(\'used\','+x[0]+')">'+x[1]+'</button>'}).join('');
  $('reTy').innerHTML=o(keep.concat(TYPES),'ty');$('reGe').innerHTML=o(keep.concat(GENS),'ge');$('reDp').innerHTML=o(yn,'dp');$('rePg').innerHTML=o(yn,'pg');
}
function reCnt(){var n=parseUidList($('reTxt').value).length;$('reCnt').textContent=money(n)+' UID'+(n===1?'':'s')}
function reLoadSel(){var a=DB.stock.filter(function(u){return selMatch(u,SEL)});if(!a.length){toast('Nothing in the current Sell selection');return}RE.used=false;reDraw();$('reTxt').value=a.join('\n');reCnt();toast(a.length+' IDs loaded from the Sell selection')}
async function reRun(){
  $('reErr').textContent='';var ids=parseUidList($('reTxt').value);
  if(!ids.length){$('reErr').textContent='Paste at least one UID';return}
  if(!RE.ty&&!RE.ge&&!RE.dp&&!RE.pg){$('reErr').textContent='Choose at least one change';return}
  if(!(await ask('Change '+ids.length+' ID(s) in the '+(RE.used?'Used':'Main')+' stock?',{title:'Apply changes?',ok:'Apply'})))return;
  $('reBtn').disabled=true;var r=await run({action:'recat',uids:ids,used:RE.used,ty:RE.ty,ge:RE.ge,dp:RE.dp,pg:RE.pg},'reErr');$('reBtn').disabled=false;if(!r)return;
  toast(r.changed+' IDs changed'+(r.missing.length?', '+r.missing.length+' not found in this stock':''));renderStats(r.stats);if(r.ustats)try{uStatsDraw(r.ustats)}catch(e){}$('reTxt').value='';reCnt();
}

/* --- Category low-stock alerts --- */
function catLimits(){try{return JSON.parse(localStorage.getItem('uvcatlow')||'{}')}catch(e){return {}}}
function catLowDraw(){
  var L=catLimits(),g=$('clGrid');if(!g)return;
  g.innerHTML='<table class="cgrid"><tr><th></th>'+GENS.map(function(x){return '<th>'+x[1]+'</th>'}).join('')+'</tr>'+TYPES.map(function(t){return '<tr><td>'+t[1]+'</td>'+GENS.map(function(x){return '<td><input class="clin" data-k="'+t[0]+x[0]+'" type="number" inputmode="numeric" min="0" placeholder="off" value="'+(L[t[0]+x[0]]||'')+'" style="padding:6px 4px;text-align:center"></td>'}).join('')+'</tr>'}).join('')+'</table>';
}
async function catLowLoad(){
  catLowDraw();var r=null;try{r=await net({action:'catlow'})}catch(e){}
  if(r&&r.ok){try{localStorage.setItem('uvcatlow',JSON.stringify(r.limits||{}))}catch(e){}catLowDraw();catLowInfo()}
}
async function catLowSave(){
  var L={};document.querySelectorAll('.clin').forEach(function(x){var n=Number(x.value);if(n>0)L[x.dataset.k]=Math.floor(n)});
  var r=await run({action:'setcatlow',limits:L},'clErr');if(!r)return;
  try{localStorage.setItem('uvcatlow',JSON.stringify(r.limits||L))}catch(e){}toast('Category alerts saved');catLowInfo();
}
function catLowInfo(){
  var el=$('catLowInfo');if(!el)return;var L=catLimits(),low=[];
  Object.keys(L).forEach(function(k){var n=(typeof CATS==='object'&&CATS[k])||0;if(L[k]>0&&n<L[k])low.push(catName(k[0],k[1]).replace(', any gender','').replace(', ',' ')+': '+n+' left (limit '+L[k]+')')});
  el.innerHTML=low.length?'<span style="color:var(--warn);font-weight:700">Low: '+esc(low.join(' \u00b7 '))+'</span>':'';
}
(function(){var o=drawCats;drawCats=function(){o();catLowInfo()}})();

/* --- Auto UID check --- */
var AUTOLAST=null;
async function autoLoad(){
  var r=null;try{r=await net({action:'autocheck'})}catch(e){}
  if(!r||!r.ok){var i0=$('autoInfo');if(i0)i0.textContent='Needs internet and the latest Code.gs.';return}
  $('abChk').checked=!!r.autobad;AUTOLAST=r.last;var l=r.last;
  $('autoInfo').innerHTML=(r.trigger===true?'Nightly check is <b>on</b> (2 AM).':r.trigger===false?'Nightly check is <b>off</b>. Tap "Turn on nightly check".':'')+'<br>'+(l?'Last check: <b>'+esc(l.when)+'</b>, '+money(l.checked)+' IDs checked, <b>'+money(l.dead.length)+' dead</b>'+(l.moved?', '+money(l.moved)+' moved to Bad':'')+'. The whole stock ('+money(l.total)+' IDs) is checked in rounds.':'No check has run yet.');
  $('autoCopy').classList.toggle('hidden',!(l&&l.dead.length));
}
async function autoSetBad(on){var r=await run({action:'setautocheck',autobad:on},'autoErr');if(r)toast(on?'Dead IDs will move to Bad automatically':'Dead IDs will only be reported');else $('abChk').checked=!on}
async function autoRun(){$('autoErr').textContent='';var r=await run({action:'runcheck'},'autoErr');if(!r)return;toast(r.checked+' checked, '+r.dead.length+' dead'+(r.moved?', '+r.moved+' moved to Bad':''));autoLoad();if(r.moved)try{await sync();renderStats(stats())}catch(e){}}
async function autoSetup(){var r=await run({action:'setupnight'},'autoErr');if(r){toast('Nightly check turned on');autoLoad()}}
function autoCopyDead(){if(AUTOLAST&&AUTOLAST.dead.length)copyText(AUTOLAST.dead.join('\n'))}
(function(){var s=window.showTab;window.showTab=function(t){s(t);if(t==='sec'){autoLoad();catLowLoad()}}})();
reDraw();reCnt();catLowDraw();
</script>
<style>
/* ===== v20: Main + Used stock in the header ===== */
.top .pill.u{background:var(--brand-soft);color:var(--brand)}
.top .pill.u.low{background:var(--warn-soft);color:var(--warn)}
.top .pill b{font-weight:800;font-variant-numeric:tabular-nums}
.sfoot .uline{display:block;margin-top:6px;font-size:12px;opacity:.9}
@media(max-width:600px){.top .pill{font-size:10.5px;padding:5px 8px;gap:5px}.top .pill::before{width:6px;height:6px}.top{gap:6px}}
</style>
<script>
/* ===== v20: header shows the Main stock and the Used stock together ===== */
var UAV=(SNAP&&SNAP.uav!=null)?SNAP.uav:null;
(function(){var o=rebuild;rebuild=function(){o();if(SNAP&&SNAP.uav!=null)UAV=SNAP.uav}})();
function pillDraw(s){
  var p=$('pill'),u=$('pillU');if(!p||!s)return;
  p.innerHTML=(s.online?'':'Offline \u00b7 ')+(s.pending?s.pending+' pending \u00b7 ':'')+'Main <b>'+money(s.available)+'</b>';
  p.classList.toggle('low',!!s.low||!s.online);
  if(u){u.classList.toggle('hidden',UAV==null);u.innerHTML='Used <b>'+money(UAV||0)+'</b>';u.classList.toggle('low',UAV!=null&&UAV<LOW)}
  var sb=$('sbUsed');if(sb)sb.textContent=UAV==null?'-':money(UAV);
}
(function(){var o=renderStats;renderStats=function(s){o(s);pillDraw(s)}})();
(function(){var o=uStatsDraw;uStatsDraw=function(s){o(s);if(s&&s.available!=null){UAV=s.available;try{pillDraw(stats())}catch(e){}}}})();
try{if(!$('app').classList.contains('hidden'))pillDraw(stats())}catch(e){}
</script>
<style>
/* ===== v21: Mix mode (old on top, fresh at the bottom) ===== */
.seg.s3{grid-template-columns:repeat(3,minmax(0,1fr))}
.seg.s3 button{padding:9px 8px;column-gap:7px}
.seg.s3 button small{font-size:10px;line-height:1.25}
@media(max-width:380px){.seg.s3 button{grid-template-columns:1fr}.seg.s3 .ic{display:none}}
</style>
<script>
/* ===== v21: Mix = some old IDs (top) + some fresh IDs (bottom) in one order ===== */
function modeLabel(m){m=String(m||'');var x=/^Mix:(\d+)$/.exec(m);if(x)return 'Mix: '+x[1]+' fresh (bottom) + the rest old (top)';if(m==='Mix')return 'Mix';return m==='Fresh'?'Fresh IDs':'Normal (oldest first)'}
function modeTag(m){m=String(m||'');return m==='Fresh'?'<span class="tag">Fresh</span>':m.indexOf('Mix')===0?'<span class="tag">Mix</span>':''}
function modeText(m,f){m=String(m||'').toLowerCase();return m==='fresh'?'Fresh (newest)':m==='mix'?'Mix: '+(Number(f)||0)+' fresh at the bottom, the rest old on top':'Normal (oldest first)'}
function mixPct(p){var q=Number($('qty').value);if(!q){toast('Enter the quantity first');return}$('mixN').value=Math.round(q*p/100);updTot()}
function uMixPct(p){var q=Number($('uQty').value);if(!q){toast('Enter the quantity first');return}$('uMixN').value=Math.round(q*p/100);uUpdTot()}
function mixInfoDraw(){
  var el=$('mixInfo');if(!el)return;var q=Number($('qty').value),f=Number($('mixN').value);
  if(MODE!=='mix'||!q){el.textContent='';el.style.color='';return}
  var bad=!Number.isInteger(f)||f<0||f>q;
  el.style.color=bad?'var(--bad)':'';el.textContent=bad?'Fresh count must be between 0 and '+q:(q-f)+' old on top + '+f+' fresh at the bottom';
}
function uMixInfoDraw(){
  var el=$('uMixInfo');if(!el)return;var q=Number($('uQty').value),f=Number($('uMixN').value);
  if(UM!=='mix'||!q){el.textContent='';el.style.color='';return}
  var bad=!Number.isInteger(f)||f<0||f>q;
  el.style.color=bad?'var(--bad)':'';el.textContent=bad?'Fresh count must be between 0 and '+q:(q-f)+' old on top + '+f+' fresh at the bottom';
}
(function(){var o=setMode;setMode=function(m){o(m);var b=$('mixBox');if(b)b.classList.toggle('hidden',m!=='mix');try{updTot()}catch(e){}}})();
(function(){var o=uSetMode;uSetMode=function(m){o(m);var b=$('uMixBox');if(b)b.classList.toggle('hidden',m!=='mix');try{uUpdTot()}catch(e){}}})();
(function(){var o=updTot;updTot=function(){var r=o.apply(this,arguments);mixInfoDraw();return r}})();
(function(){var o=uUpdTot;uUpdTot=function(){var r=o.apply(this,arguments);uMixInfoDraw();return r}})();
</script>
<script>
/* ===== v22: WhatsApp - message the customer directly (IDs + receipt) and send reminders ===== */
var PH=LS.get('uvph')||{}, DUES={}, LASTSALE=null, WACB=null, REMG={};
function lsg(k){try{return localStorage.getItem(k)}catch(e){return null}}
function lsp(k,v){try{localStorage.setItem(k,v)}catch(e){}}
function waNorm(n){
  var s=String(n||'').trim(),plus=s.charAt(0)==='+';s=s.replace(/\D/g,'');if(!s)return '';
  if(plus)return s;if(s.indexOf('00')===0)return s.slice(2);
  var cc=lsg('uvwacc')||'92';if(s.charAt(0)==='0')return cc+s.slice(1);if(s.length<=10)return cc+s;return s;
}
function phQ(){return LS.get('uvphq')||[]}
async function phFlush(){var q=phQ(),left=[];for(var i=0;i<q.length;i++){try{var r=await net({action:'setphone',customer:q[i].c,phone:q[i].p});if(!(r&&r.ok))left.push(q[i])}catch(e){left.push(q[i])}}LS.set('uvphq',left)}
async function phLoad(){
  try{var r=await net({action:'phones'});if(r&&r.ok){var q=phQ();PH=Object.assign({},r.phones||{});q.forEach(function(x){PH[String(x.c).toLowerCase()]=x.p});DUES=r.dues||{};LS.set('uvph',PH);phFlush()}}catch(e){}
}
function phSave(name,raw){
  var p=waNorm(raw),k=String(name||'').trim().toLowerCase();if(!k||p.length<8||p.length>15)return false;
  if(PH[k]===p)return true;PH[k]=p;LS.set('uvph',PH);var q=phQ();q.push({c:String(name).trim(),p:p});LS.set('uvphq',q);phFlush();return true;
}
function phFill(nameId,numId){
  var el=$(numId);if(!el)return;var p=PH[($(nameId).value||'').trim().toLowerCase()];
  if(p){if(el.value===''||el.dataset.auto==='1'){el.value=p;el.dataset.auto='1'}}else if(el.dataset.auto==='1'){el.value='';el.dataset.auto=''}
}
(function(){var o=fillRate;fillRate=function(){o();try{phFill('cust','waNum')}catch(e){}}})();
(function(){var o=uFillRate;uFillRate=function(){o();try{phFill('uCust','uWaNum')}catch(e){}}})();
(function(){var o=saveName;saveName=function(n){
  o(n);try{var c=String(n||'').trim(),a=($('cust').value||'').trim()===c?$('waNum'):$('uWaNum');if(a&&a.value.trim())phSave(c,a.value)}catch(e){}
  setTimeout(function(){[['cust','waNum'],['uCust','uWaNum']].forEach(function(p){if(!($(p[0]).value||'').trim()){$(p[1]).value='';$(p[1]).dataset.auto=''}})},60);
}})();

/* --- WhatsApp message builder + sender --- */
function waOpenTo(num,text){var u='https://wa.me/'+num+'?text='+encodeURIComponent(text);try{if(window.Android&&Android.openUrl){Android.openUrl(u);return}}catch(e){}window.open(u,'_blank')}
function waBuild(s){
  var w=Number(lsg('uvwar')||24),t=new Date(),k=String(s.customer).trim().toLowerCase(),d=s.ts?new Date(Number(s.ts)):null;
  var day=d?(d.toDateString()===t.toDateString()?'Aaj':fmtD(d.getTime())):(s.dateStr||'Aaj');
  var head='Assalam o Alaikum '+s.customer+',\n'+day+(s.qty?' aapko '+s.qty+' IDs di gayi hain':' ki update')+(s.order?' (Order #'+s.order+')':'')+'.'+(Number(s.rate)?'\nRate: '+money(s.rate):'')+(Number(s.amount)?'\nTotal: '+money(s.amount):'')+(DUES[k]>0?'\nAapka '+money(DUES[k])+' udhaar pending hai.':'');
  var foot='\n\nAgar koi ID login na ho to '+w+' ghante ke andar bata dein. Shukriya!'+(lsg('uvwafoot')?'\n'+lsg('uvwafoot'):'');
  var ids=(s.ids||[]).map(function(u){return pwOf(u)?u+'|'+pwOf(u):u}).join('\n');
  if(!ids||lsg('uvwaids')==='0')return{text:head+foot};
  var full=head+'\n\n'+ids+foot;
  return full.length<=3500?{text:full}:{text:head+'\n\n(IDs bahut zyada hain, alag message mein bhej raha hun)'+foot,copy:ids};
}
function waDeliverText(name,text,copy){
  var go=function(num){if(copy){copyText(copy);toast('IDs copied. Paste them in the chat after it opens')}if(!num){shareText(copy?text+'\n\n'+copy:text);return}waOpenTo(num,text)};
  var p=PH[String(name).trim().toLowerCase()];if(p)go(p);else waAsk(name,go);
}
function waDeliver(s){var m=waBuild(s);waDeliverText(s.customer,m.text,m.copy)}
function waAsk(name,cb){WACB=cb;$('waName').textContent=name;$('waNumIn').value='';$('waErr').textContent='';showModal('waModal');setTimeout(function(){$('waNumIn').focus()},80)}
function waAskGo(skip){
  var cb=WACB;
  if(skip){WACB=null;closeModal();if(cb)cb(null);return}
  var p=waNorm($('waNumIn').value);if(p.length<8||p.length>15){$('waErr').textContent='Enter a valid WhatsApp number';return}
  phSave($('waName').textContent,p);WACB=null;closeModal();if(cb)cb(p);
}
/* result popup (main and used) */
function waSale(){if(LASTSALE)waDeliver(LASTSALE)}
(function(){var o=drawResMeta;drawResMeta=function(c,r){o(c,r);var n=r.uids.length;LASTSALE={customer:c,order:typeof r.order==='number'?r.order:'',qty:n,rate:r.amount&&n?r.amount/n:0,amount:r.amount,ts:Date.now(),ids:LASTIDS.slice()};if(lsg('uvwaauto')==='1')setTimeout(waSale,500)}})();
(function(){var o=uRenderRes;uRenderRes=function(){o();var L=ULAST;if(!L)return;LASTSALE={customer:L.customer,order:L.order,qty:L.uids.length,rate:L.amount&&L.uids.length?L.amount/L.uids.length:0,amount:L.amount,ts:Date.now(),ids:L.uids.slice()};if(lsg('uvwaauto')==='1')setTimeout(waSale,500)}})();
/* orders list, order popup */
function waRow(i){var h=ROWS[i];waDeliver({customer:h.customer,order:h.order,qty:h.qty,rate:h.rate,amount:h.amount,ts:h.ts,dateStr:h.date,ids:h.uids})}
function uWa(i){var h=UL[i];waDeliver({customer:h.customer,order:h.order,qty:h.uids.length,rate:h.rate,amount:h.amount,ts:h.ts,dateStr:h.date,ids:h.uids})}
function odWa(){var o=OD;waDeliver({customer:o.customer,order:o.order,qty:o.qty,rate:o.rate,amount:o.amount,ts:o.ts,dateStr:o.date,ids:o.uids})}
/* udhaar reminder: straight to the customer's WhatsApp */
function remind(n,b){waDeliverText(n,'Assalam o Alaikum '+n+',\nAapka '+money(b)+' udhaar pending hai. Meherbani karke jald ada kar dein.\nShukriya'+(lsg('uvwafoot')?'\n'+lsg('uvwafoot'):''))}
function waGiven(k){var e=REMG[k];if(e)waDeliver({customer:e.name,order:e.ord.join(', #'),qty:e.qty,ts:Date.now(),ids:[]})}
async function remindersCard(){
  var old=$('remCard');if(old)old.remove();var box=$('moneyBox');if(!box||typeof MN==='undefined'||!MN)return;
  var t0=new Date();t0.setHours(0,0,0,0);var T0=t0.getTime(),g={};
  var add=function(name,qty,ord){var k=String(name).trim().toLowerCase(),e=g[k]=g[k]||{name:name,qty:0,ord:[]};e.qty+=qty;if(ord!=='')e.ord.push(ord)};
  DB.sales.forEach(function(x){if(x.status!=='Undone'&&Number(x.date)>=T0)add(x.customer,x.uids.length,x.order)});
  try{var r=await net({action:'usedorders'});if(r&&r.ok)r.orders.forEach(function(h){if(h.status!=='Undone'&&Number(h.ts)>=T0)add(h.customer,Number(h.qty)||0,'U'+h.order)})}catch(e){}
  REMG=g;var keys=Object.keys(g),dues=(MN.dues||[]).filter(function(d){return d.bal>0});
  var s=document.createElement('section');s.className='card';s.id='remCard';
  s.innerHTML='<h3>WhatsApp reminders</h3><p class="sub">Tap to open the customer\'s WhatsApp with the message ready. You only press Send.</p>'
   +'<div class="selinfo" style="margin:0 0 6px"><b>Given IDs today</b> ('+keys.length+')</div>'
   +(keys.length?keys.map(function(k){var e=g[k],has=PH[k]?'':' <span class="tag">no number</span>';return '<div class="h-item"><div class="who"><b>'+esc(e.name)+has+'</b><span>'+money(e.qty)+' IDs today</span></div><button class="btn sm" onclick="waGiven(\''+k.replace(/\\/g,'\\\\').replace(/'/g,"\\'")+'\')">WhatsApp</button></div>'}).join(''):'<div class="empty" style="padding:8px 0">No IDs given today.</div>')
   +'<div class="selinfo" style="margin:14px 0 6px"><b>Udhaar pending</b> ('+dues.length+')</div>'
   +(dues.length?dues.map(function(d){return '<div class="h-item"><div class="who"><b>'+esc(d.name)+(PH[String(d.name).trim().toLowerCase()]?'':' <span class="tag">no number</span>')+'</b><span>owes '+money(d.bal)+'</span></div><button class="btn sm" data-n="'+esc(d.name)+'" data-b="'+d.bal+'" onclick="remind(this.dataset.n,Number(this.dataset.b))">WhatsApp</button></div>'}).join(''):'<div class="empty" style="padding:8px 0">No pending udhaar.</div>');
  var o2=$('remCard');if(o2)o2.remove();box.insertBefore(s,box.firstChild);
}
(function(){var o=moneyExtras;moneyExtras=function(){o();remindersCard()}})();
/* settings */
function waCfg(k,v){lsp(k,v);toast('Saved')}
function waCfgLoad(){
  var a=$('waCC'),b=$('waIdsChk'),c=$('waAutoChk'),d=$('waFoot');if(!a)return;
  a.value=lsg('uvwacc')||'92';b.checked=lsg('uvwaids')!=='0';c.checked=lsg('uvwaauto')==='1';d.value=lsg('uvwafoot')||'';
}
(function(){var s=window.showTab;window.showTab=function(t){s(t);if(t==='sec')waCfgLoad()}})();
(function(){var o=enter;enter=function(){var r=o.apply(this,arguments);try{phLoad()}catch(e){}return r}})();
setInterval(function(){if(!$('app').classList.contains('hidden')&&!document.hidden)phLoad()},300000);
if(!$('app').classList.contains('hidden'))phLoad();
</script>
</body>
</html>`;

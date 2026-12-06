/**
 * AKASH PORTFOLIO V9 - Google Apps Script backend
 *
 * SAFE BY DESIGN
 *  - Never edits or deletes your existing "Transactions" or "Snapshots" tabs (read-only via action "legacy").
 *  - Writes only to its own tabs: Investors, V9_Transactions, SIP_Master, SIP_Installments, App_State, SIP_Audit_Log.
 *  - Upsert by id; a row is overwritten only by a newer or equal "u" (updated) stamp. Nothing is deleted.
 *  - Secret token lives in Script Properties (TOKEN), never in this code or the GitHub repo.
 *
 * SETUP: see the steps in the chat / README. Deploy as Web app: Execute as "Me", access "Anyone".
 */
var SCHEMA = {
  Investors:        { h: ['id','name','u'], num: [], key: 'id' },
  V9_Transactions:  { h: ['id','inv','cls','name','side','qty','price','p2','chg','amt','date','status','note','u'],
                      num: ['qty','price','p2','chg','amt'], key: 'id' },
  SIP_Master:       { h: ['id','inv','type','name','sym','amt','freq','day','start','end','mode','status','rec','note','u'],
                      num: ['amt','day'], key: 'id' },
  SIP_Installments: { h: ['key','state','inv','date','amt','px','units','chg','ref','cash','upi','other','note','u'],
                      num: ['amt','px','units','chg','cash','upi','other'], key: 'key' },
  App_State:        { h: ['key','value','u'], num: [], key: 'key' }
};
var AUDIT = 'SIP_Audit_Log';
var AUDIT_H = ['ts','action','detail'];

function setup() {            // run once from the editor to create the tabs and authorize
  ensureSheets_(ss_());
  Logger.log('Tabs ready. Now add Script property TOKEN, then deploy as Web app.');
}

function doGet() {
  return json_({ ok: true, app: 'AKASH PORTFOLIO V9', note: 'POST only' });
}

function doPost(e) {
  var out;
  try {
    var b = JSON.parse(e.postData.contents);
    var tok = PropertiesService.getScriptProperties().getProperty('TOKEN');
    if (!tok) throw new Error('Server TOKEN not set (Project Settings > Script properties).');
    if (!b.token || !safeEq_(String(b.token), tok)) throw new Error('Unauthorized');
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try { out = route_(b); } finally { lock.releaseLock(); }
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return json_(out);
}

function route_(b) {
  var ss = ss_();
  ensureSheets_(ss);
  switch (b.action) {
    case 'ping':   return { ok: true, serverTime: new Date().toISOString() };
    case 'pull':   return pull_(ss);
    case 'upsert': return upsert_(ss, b);
    case 'backup': return backup_(ss);
    case 'legacy': return legacy_(ss);
    default: throw new Error('Unknown action: ' + b.action);
  }
}

function pull_(ss) {
  var t = {};
  Object.keys(SCHEMA).forEach(function (n) { t[n] = read_(ss.getSheetByName(n)); });
  return { ok: true, tables: t, serverTime: new Date().toISOString() };
}

function upsert_(ss, b) {
  var res = {}, tables = b.tables || {};
  Object.keys(SCHEMA).forEach(function (n) {
    if (!tables[n] || !tables[n].length) return;
    var def = SCHEMA[n], sh = ss.getSheetByName(n), h = def.h;
    var data = sh.getDataRange().getValues();
    var kc = h.indexOf(def.key), uc = h.indexOf('u');
    var idx = {};
    for (var i = 1; i < data.length; i++) idx[String(data[i][kc])] = i;
    var add = [], upd = 0, skipped = 0;
    tables[n].forEach(function (r) {
      var k = String(r[def.key] == null ? '' : r[def.key]);
      if (!k) return;
      var row = h.map(function (c) { var v = r[c]; return (v == null || v === undefined) ? '' : v; });
      if (idx[k] === undefined) { add.push(row); idx[k] = -1; return; }
      if (idx[k] < 0) return;                                  // duplicate in same batch
      var ex = data[idx[k]];
      var exU = uc >= 0 ? String(ex[uc] || '') : '', inU = uc >= 0 ? String(r.u || '') : '';
      if (inU < exU) { skipped++; return; }                    // server copy is newer
      if (JSON.stringify(ex.map(String)) === JSON.stringify(row.map(String))) return;
      sh.getRange(idx[k] + 1, 1, 1, h.length).setValues([row]); upd++;
    });
    if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, h.length).setValues(add);
    res[n] = { added: add.length, updated: upd, skippedNewerOnServer: skipped };
  });
  if (b.audit && b.audit.length) {
    var as = ss.getSheetByName(AUDIT), seen = {}, rows = as.getDataRange().getValues();
    for (var j = 1; j < rows.length; j++) seen[rows[j].join('|')] = 1;
    var na = [];
    b.audit.forEach(function (a) {
      var r = [String(a.ts || ''), String(a.action || ''), String(a.detail || '')];
      if (!seen[r.join('|')]) { na.push(r); seen[r.join('|')] = 1; }
    });
    if (na.length) as.getRange(as.getLastRow() + 1, 1, na.length, 3).setValues(na);
    res[AUDIT] = { added: na.length };
  }
  return { ok: true, result: res, serverTime: new Date().toISOString() };
}

function backup_(ss) {          // copies only the V9 tabs; prunes only old bk_ copies (keeps newest 10 stamps)
  var stamp = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyMMdd-HHmmss');
  Object.keys(SCHEMA).concat([AUDIT]).forEach(function (n) {
    var c = ss.getSheetByName(n).copyTo(ss);
    c.setName(('bk_' + stamp + '_' + n).slice(0, 99));
  });
  var stamps = {};
  ss.getSheets().forEach(function (s) { var m = s.getName().match(/^bk_(\d{6}-\d{6})_/); if (m) stamps[m[1]] = 1; });
  var keep = Object.keys(stamps).sort().reverse().slice(0, 10);
  ss.getSheets().forEach(function (s) {
    var m = s.getName().match(/^bk_(\d{6}-\d{6})_/);
    if (m && keep.indexOf(m[1]) < 0) ss.deleteSheet(s);
  });
  return { ok: true, name: 'bk_' + stamp };
}

function legacy_(ss) {          // READ-ONLY view of your existing tabs, to map them later
  var out = {};
  ['Transactions', 'Snapshots'].forEach(function (n) {
    var sh = ss.getSheetByName(n);
    if (!sh) { out[n] = null; return; }
    var v = sh.getDataRange().getDisplayValues();
    out[n] = { headers: v[0] || [], rowCount: Math.max(0, v.length - 1), rows: v.slice(1, 2001) };
  });
  return { ok: true, legacy: out };
}

/* ---------- helpers ---------- */
function ss_() {
  var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');   // only needed if script is not bound to the sheet
  var s = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  if (!s) throw new Error('No spreadsheet: bind this script to your Sheet or set Script property SHEET_ID.');
  return s;
}

function ensureSheets_(ss) {
  Object.keys(SCHEMA).forEach(function (n) { ensure_(ss, n, SCHEMA[n].h, SCHEMA[n].num); });
  ensure_(ss, AUDIT, AUDIT_H, []);
}

function ensure_(ss, name, headers, num) {
  var sh = ss.getSheetByName(name);
  if (sh) return sh;
  sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);
  headers.forEach(function (c, i) {                       // text format keeps dates/ids exactly as sent
    if (num.indexOf(c) < 0) sh.getRange(1, i + 1, sh.getMaxRows(), 1).setNumberFormat('@');
  });
  return sh;
}

function read_(sh) {
  var v = sh.getDataRange().getValues(), tz = sh.getParent().getSpreadsheetTimeZone();
  if (v.length < 2) return [];
  var h = v[0], out = [];
  for (var i = 1; i < v.length; i++) {
    var o = {};
    for (var c = 0; c < h.length; c++) {
      var x = v[i][c];
      if (x instanceof Date) x = Utilities.formatDate(x, tz, 'yyyy-MM-dd');   // only if someone typed a real date by hand
      o[h[c]] = x;
    }
    out.push(o);
  }
  return out;
}

function safeEq_(a, b) {
  if (a.length !== b.length) return false;
  var r = 0;
  for (var i = 0; i < a.length; i++) r |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return r === 0;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

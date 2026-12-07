/**
 * AKASH PORTFOLIO V9 - Google Apps Script backend
 *
 * SAFE BY DESIGN
 *  - Never edits or deletes your existing "Transactions" or "Snapshots" tabs (read-only via action "legacy").
 *  - Reads public rate pages (action "rates") and writes only to its own tabs: Investors, V9_Transactions, SIP_Master, SIP_Installments, App_State, SIP_Audit_Log.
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
    case 'rates':  return rates_();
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


/* ---------- LIVE RATES (GRT + KJPL) ----------
 * Fetches the public pages, reads the numbers, and REMEMBERS the last good value of every field in
 * Script property RATES_LAST. When a page has no new number (market closed, page changed, site down),
 * the last good value is returned with its original time, so the app keeps showing the last close.
 * Run testRates() once from the editor: it asks Google to allow "connect to an external service"
 * and prints what was read, so you can see if the parsing matches the sites. */
function testRates() { Logger.log(JSON.stringify(rates_(), null, 1)); }

function rates_() {
  var P = PropertiesService.getScriptProperties(), last = {};
  try { last = JSON.parse(P.getProperty('RATES_LAST') || '{}'); } catch (e) { last = {}; }
  var got = { GRT: { v: {}, err: '' }, KJPL: { v: {}, err: '' } };
  try { got.KJPL.v = kjpl_(); } catch (e) { got.KJPL.err = String(e && e.message || e); }
  try { got.GRT.v = grt_(); } catch (e) { got.GRT.err = String(e && e.message || e); }
  var now = new Date().toISOString(), res = {};
  ['GRT', 'KJPL'].forEach(function (s) {
    var L = last[s] || {}, v = got[s].v, fresh = 0;
    Object.keys(v).forEach(function (k) {
      if (v[k] !== null && v[k] !== undefined && v[k] !== '') { L[k] = v[k]; L[k + '_at'] = now; fresh++; }
    });
    last[s] = L;
    res[s] = { v: L, fresh: fresh, err: got[s].err, fetchedAt: now };
  });
  P.setProperty('RATES_LAST', JSON.stringify(last));
  return { ok: true, rates: res, serverTime: now };
}

function page_(url) {
  var r = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true,
    headers: { 'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120 Safari/537.36' } });
  if (r.getResponseCode() >= 400) throw new Error('HTTP ' + r.getResponseCode() + ' from ' + url);
  return r.getContentText().replace(/<script[\s\S]*?<\/script>/gi, ' ').replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<[^>]+>/g, ' ').replace(/&nbsp;|&#8377;|&#x20B9;/gi, ' ').replace(/\s+/g, ' ');
}
function num_(s) { if (s === null || s === undefined) return null; var n = parseFloat(String(s).replace(/,/g, '')); return isNaN(n) ? null : n; }
function grab_(t, re) { var m = t.match(re); return m ? m : null; }

function kjpl_() {
  var t = page_('http://www.kjpl.in/'), v = {}, m;
  var T = '(\\d{2}-\\d{2}-\\d{4} \\d{1,2}:\\d{2}(?::\\d{2})? ?[ap]m)';
  m = grab_(t, new RegExp('MJDTA RATE \\(Without GST\\)\\s*GOLD:?\\s*\\D{0,8}([\\d,.]+)\\s*SILVER:?\\s*\\D{0,8}([\\d,.]+)\\s*UPDATED:?\\s*' + T, 'i'));
  if (m) { v.mj = num_(m[1]); v.s = num_(m[2]); v.mjT = m[3]; }
  m = grab_(t, new RegExp('MJDTA RATE \\(With GST\\)\\s*GOLD:?\\s*\\D{0,8}([\\d,.]+)\\s*SILVER:?\\s*\\D{0,8}([\\d,.]+)', 'i'));
  if (m) { v.mjg = num_(m[1]); v.sg = num_(m[2]); }
  m = grab_(t, new RegExp('GOLD AM Fix:?\\s*\\(\\$\\)\\s*([\\d,.]+)\\s*' + T + '?', 'i'));
  if (m) { v.lbAm = num_(m[1]); v.lbAmT = m[2] || ''; }
  m = grab_(t, new RegExp('GOLD PM Fix:?\\s*\\(\\$\\)\\s*([\\d,.]+)\\s*' + T + '?', 'i'));
  if (m) { v.lbPm = num_(m[1]); v.lbPmT = m[2] || ''; }
  m = grab_(t, new RegExp('SILVER Fix:?\\s*\\(\\$\\)\\s*([\\d,.]+)\\s*' + T + '?', 'i'));
  if (m) { v.lbS = num_(m[1]); v.lbST = m[2] || ''; }
  // live dollar table: only numeric rows count; "-" rows (market closed) are ignored, so the last value stays
  m = grab_(t, /GOLD \(\$\)\s+([\d,.]{3,})\s+([\d,.]{3,})/i);
  if (m) { v.gb = num_(m[1]); v.gs = num_(m[2]); }
  m = grab_(t, /SILVER \(\$\)\s+([\d,.]{2,})\s+([\d,.]{2,})/i);
  if (m) { v.sb = num_(m[1]); v.ss = num_(m[2]); }
  if (!Object.keys(v).length) throw new Error('No rates found on kjpl.in (page layout may have changed)');
  return v;
}

function grt_() {
  var urls = ['https://www.grtjewels.com/', 'https://www.grtjewels.com/gold-jewellery'], err = '';
  for (var i = 0; i < urls.length; i++) {
    try {
      var t = page_(urls[i]), v = {};
      [['24', 'k24'], ['22', 'k22'], ['18', 'k18'], ['14', 'k14'], ['9', 'k9']].forEach(function (p) {
        var m = grab_(t, new RegExp('GOLD\\s*' + p[0] + '\\s*KT\\s*/\\s*1\\s*g\\s*-?\\s*\\D{0,8}([\\d,]{3,})', 'i'));
        v[p[1]] = m ? num_(m[1]) : null;
      });
      var pt = grab_(t, /PLATINUM\s*1\s*g\s*-?\s*\D{0,8}([\d,]{3,})/i), sv = grab_(t, /SILVER\s*1\s*g\s*-?\s*\D{0,8}([\d,]{2,})/i);
      v.pt = pt ? num_(pt[1]) : null; v.s = sv ? num_(sv[1]) : null;
      if (v.k24 || v.k22) return v;
      err = 'Gold rates not found in ' + urls[i] + ' (the site may load them with a script)';
    } catch (e) { err = String(e && e.message || e); }
  }
  throw new Error(err || 'GRT rates not found');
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

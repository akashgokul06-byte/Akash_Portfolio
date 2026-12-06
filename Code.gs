// Gold Vault – Apps Script back-end. Bind to a Google Sheet (Extensions > Apps Script).
// Deploy: Deploy > New deployment > Web app > Execute as: Me, Access: Anyone.
const TOKEN = 'CHANGE_ME_TO_A_SECRET';
// Paste your Google Sheet ID here (the long text in the sheet's URL between /d/ and /edit).
const SHEET_ID = 'PASTE_YOUR_SHEET_ID_HERE';
function ss_() {
  if (SHEET_ID.indexOf('PASTE') !== 0) return SpreadsheetApp.openById(SHEET_ID);
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  // Standalone script: find or create the data sheet automatically.
  const p = PropertiesService.getScriptProperties(), id = p.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const n = SpreadsheetApp.create('Akash Portfolio Data');
  p.setProperty('SHEET_ID', n.getId());
  return n;
}
// Run this once from the editor: it authorises the script and logs your data sheet's link.
function setup() { sheet_(); snapSheet_(); Logger.log(ss_().getUrl()); }
const HEAD = ['id','date','category','name','side','qty','price','fees','notes'];

function sheet_() {
  const ss = ss_();
  let s = ss.getSheetByName('Transactions');
  if (!s) { s = ss.insertSheet('Transactions'); s.appendRow(HEAD); s.setFrozenRows(1); s.getRange('B:B').setNumberFormat('@'); }
  return s;
}
function snapSheet_() {
  const ss = ss_();
  let s = ss.getSheetByName('Snapshots');
  if (!s) { s = ss.insertSheet('Snapshots'); s.appendRow(['date','value','invested','g24','g22']); s.setFrozenRows(1); s.getRange('A:A').setNumberFormat('@'); }
  return s;
}
function snaps_() {
  const v = snapSheet_().getDataRange().getValues(); v.shift();
  return v.filter(r => r[0]).map(r => ({ date: r[0] instanceof Date ? Utilities.formatDate(r[0], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(r[0]), value: +r[1], invested: +r[2], g24: +r[3], g22: +r[4] }));
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function rows_() {
  const v = sheet_().getDataRange().getValues(); v.shift();
  return v.filter(r => r[0]).map(r => {
    const o = {}; HEAD.forEach((h, i) => o[h] = r[i]);
    if (o.date instanceof Date) o.date = Utilities.formatDate(o.date, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    return o;
  });
}

function rate_() {
  const c = CacheService.getScriptCache(), hit = c.get('rate');
  if (hit) return JSON.parse(hit);
  const gold = JSON.parse(UrlFetchApp.fetch('https://api.gold-api.com/price/XAU').getContentText());
  const fx = JSON.parse(UrlFetchApp.fetch('https://open.er-api.com/v6/latest/USD').getContentText());
  const g24 = gold.price * fx.rates.INR / 31.1035;
  const r = { usdOz: gold.price, inr: fx.rates.INR, g24: g24, g22: g24 * 22 / 24, time: new Date().toISOString() };
  c.put('rate', JSON.stringify(r), 1800);
  return r;
}

function doGet(e) {
  try {
    if (e.parameter.token !== TOKEN) return out_({ error: 'Wrong token' });
    if (e.parameter.action === 'rate') return out_(rate_());
    return out_({ rows: rows_(), snaps: snaps_() });
  } catch (err) { return out_({ error: String(err) }); }
}

function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents);
    if (b.token !== TOKEN) return out_({ error: 'Wrong token' });
    const s = sheet_();
    if (b.action === 'add') {
      const r = b.row, id = Utilities.getUuid();
      s.appendRow([id, r.date, r.category, r.name, r.side, +r.qty, +r.price, +r.fees || 0, r.notes || '']);
      return out_({ ok: true, id: id });
    }
    if (b.action === 'delete') {
      const ids = s.getRange(1, 1, s.getLastRow(), 1).getValues().flat();
      const i = ids.indexOf(b.id);
      if (i > 0) s.deleteRow(i + 1);
      return out_({ ok: true });
    }
    if (b.action === 'snap') {
      const ss = snapSheet_(), r = b.snap;
      const d = ss.getDataRange().getValues().map(x => String(x[0] instanceof Date ? Utilities.formatDate(x[0], Session.getScriptTimeZone(), 'yyyy-MM-dd') : x[0]));
      const vals = [r.date, +r.value, +r.invested, +r.g24, +r.g22], i = d.indexOf(r.date);
      if (i > 0) ss.getRange(i + 1, 1, 1, 5).setValues([vals]); else ss.appendRow(vals);
      return out_({ ok: true });
    }
    return out_({ error: 'Unknown action' });
  } catch (err) { return out_({ error: String(err) }); }
}

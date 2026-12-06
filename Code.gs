// Gold Vault – Apps Script back-end. Bind to a Google Sheet (Extensions > Apps Script).
// Deploy: Deploy > New deployment > Web app > Execute as: Me, Access: Anyone.
const TOKEN = 'CHANGE_ME_TO_A_SECRET';
const HEAD = ['id','date','category','name','side','qty','price','fees','notes'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName('Transactions');
  if (!s) { s = ss.insertSheet('Transactions'); s.appendRow(HEAD); s.setFrozenRows(1); s.getRange('B:B').setNumberFormat('@'); }
  return s;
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
    return out_({ rows: rows_() });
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
    return out_({ error: 'Unknown action' });
  } catch (err) { return out_({ error: String(err) }); }
}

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
    if (e.parameter.action === 'sips') return out_(sipList9_());
    return out_({ rows: rows_(), snaps: snaps_() });
  } catch (err) { return out_({ error: String(err) }); }
}

function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents);
    if (b.token !== TOKEN) return out_({ error: 'Wrong token' });
    const s = sheet_();
    if (b.action === 'sipSave') { var sp=b.sip; if(!sp||!sp.id||!sp.startDate||!sp.investor||!(+sp.amount>0)) throw new Error('Incomplete SIP details'); sipWrite9_('SIP_Master',sp.id,sp); sipBuild9_(sp); return out_({ok:true,id:sp.id}); }
    if (b.action === 'sipHoliday') { var h=b.holiday; if(!h||!h.date||!h.calendar||!h.reason) throw new Error('Holiday details required'); h.id=h.calendar+'_'+h.date; sipWrite9_('SIP_Holidays',h.id,h); return out_({ok:true}); }
    if (b.action === 'sipCoverage') { var c=b.coverage; if(!c||!c.calendar||!c.year||!c.source) throw new Error('Calendar coverage details required'); c.id=c.calendar+'_'+c.year; c.confirmedAt=new Date().toISOString(); sipWrite9_('SIP_Calendar_Coverage',c.id,c); return out_({ok:true}); }
    if (b.action === 'sipExecute') { var a=sipRead9_('SIP_Installments').filter(x=>x.id===b.id)[0]; if(!a) throw new Error('Instalment not found'); if(a.status==='EXECUTED') throw new Error('Already executed'); var p=+b.price,m=+b.amount;if(!(p>0&&m>0))throw new Error('Valid amount and price required'); a.status='EXECUTED';a.actualDate=b.actualDate;a.navDate=b.actualDate;a.actualAmount=m;a.executionPrice=p;a.units=m/p;a.executedAt=new Date().toISOString();sipWrite9_('SIP_Installments',a.id,a); sheet_().appendRow([Utilities.getUuid(),b.actualDate,a.asset,'SIP: '+a.sipName,'BUY',a.units,p,0,'SIP ID '+a.sipId+'; actual amount '+m]);return out_({ok:true,units:a.units}); }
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


// V9 SIP storage. Adds separate sheets and leaves legacy transaction/snapshot data untouched.
function sipSheet9_(n){var s=ss_().getSheetByName(n);if(!s){s=ss_().insertSheet(n);s.appendRow(['id','payload']);s.setFrozenRows(1)}return s}
function sipRead9_(n){var v=sipSheet9_(n).getDataRange().getValues();v.shift();return v.filter(r=>r[0]).map(r=>JSON.parse(r[1]))}
function sipWrite9_(n,id,o){var s=sipSheet9_(n),v=s.getDataRange().getValues(),i=-1;for(var k=1;k<v.length;k++)if(String(v[k][0])===String(id)){i=k+1;break}var row=[id,JSON.stringify(o)];if(i>0)s.getRange(i,1,1,2).setValues([row]);else s.appendRow(row)}
function sipBuild9_(sip){var hol=sipRead9_('SIP_Holidays'),cov=sipRead9_('SIP_Calendar_Coverage'),old=sipRead9_('SIP_Installments'),start=new Date(sip.startDate+'T12:00:00'),end=sip.endDate?new Date(sip.endDate+'T12:00:00'):new Date(start.getFullYear()+2,start.getMonth(),start.getDate()),d=new Date(start),count=0,today=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyy-MM-dd');while(d<=end&&count++<300){var original=Utilities.formatDate(d,Session.getScriptTimeZone(),'yyyy-MM-dd'),id=sip.id+'_'+original,day=+sip.day||d.getDate();if(['MONTHLY','QUARTERLY','HALF-YEARLY','YEARLY'].indexOf(sip.frequency)>=0){var candidate=new Date(d);candidate.setDate(Math.min(day,new Date(d.getFullYear(),d.getMonth()+1,0).getDate()));if(candidate>=start&&candidate<=end)original=Utilities.formatDate(candidate,Session.getScriptTimeZone(),'yyyy-MM-dd');else original=null;}if(original){id=sip.id+'_'+original;var existing=old.filter(x=>x.id===id)[0];if(!existing||(['EXECUTED','CANCELLED'].indexOf(existing.status)<0)){var cal=sip.calendar||'MF',expected=new Date(original+'T12:00:00'),reasons=[];for(var z=0;z<370;z++){var ds=Utilities.formatDate(expected,Session.getScriptTimeZone(),'yyyy-MM-dd'),wk=expected.getDay()===0||expected.getDay()===6,h=hol.filter(x=>x.calendar===cal&&x.date===ds);if(wk)reasons.push('WEEKEND');if(h.length)reasons.push(h[0].reason);if(!wk&&!h.length)break;expected.setDate(expected.getDate()+1)}var ex=Utilities.formatDate(expected,Session.getScriptTimeZone(),'yyyy-MM-dd'),verified=cov.some(x=>x.calendar===cal&&String(x.year)===original.slice(0,4)),o=existing||{id:id,sipId:sip.id,investor:sip.investor,sipName:sip.name,asset:sip.asset,originalDate:original,amount:sip.amount,status:ex<today?'DUE':'UPCOMING',createdAt:new Date().toISOString()};o.calendar=cal;o.expectedDate=ex;o.adjustment=reasons.join(' + ')||'NO WEEKEND SHIFT';o.calendarStatus=verified?'YEAR HAS REGISTERED CALENDAR COVERAGE':'CALENDAR VERIFICATION REQUIRED';o.amount=sip.amount;if(o.status!=='EXECUTED'&&o.status!=='CANCELLED')o.status=ex<today?'DUE':'UPCOMING';sipWrite9_('SIP_Installments',id,o)}}if(['MONTHLY','QUARTERLY','HALF-YEARLY','YEARLY'].indexOf(sip.frequency)>=0){d.setDate(1);d.setMonth(d.getMonth()+({MONTHLY:1,QUARTERLY:3,'HALF-YEARLY':6,YEARLY:12}[sip.frequency]));}else d.setDate(d.getDate()+(sip.frequency==='WEEKLY'?7:1));}}
function sipList9_(){var a=sipRead9_('SIP_Master');a.forEach(sipBuild9_);return {sips:a,installments:sipRead9_('SIP_Installments'),holidays:sipRead9_('SIP_Holidays')}}

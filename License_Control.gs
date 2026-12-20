/**
 * LICENSE CONTROL  -  SHUDHU OWNER (apnar) er jonno.  Ei file client k DIBENNA.
 *
 * Ei project ta apnar NIJER Google account e thakbe (client er account e na).
 * Eta duita kaj kore:
 *   1) PUBLIC license API  : client er page / backend ei URL e jiggesh kore "system chalu ache ki na, kon banner dekhabo".
 *   2) PRIVATE admin panel : apni phone/computer theke ON/OFF, banner lekha, meyad (valid till) thik korben.
 *
 * Data thake ei Sheet er "Clients" tab e (apni chaile shorashori sheet e-o bodlate paren).
 */

const CLIENTS_SHEET = 'Clients';
const OWNER_TZ = 'Asia/Dhaka';
const WARN_DAYS = 5;          // meyad shesh hoyar koto din age theke nijei "meyad shesh hoye ashche" banner dekhabe
const DEFAULT_CONTACT = '';   // lock screen e dekhabe, jemon: 'বিকাশ/যোগাযোগ: 01XXXXXXXXX'  (client wise alada-o deya jay)
const DEFAULT_LOCK_MSG = 'আপনার ১ মাস পূর্ণ হয়েছে। এখন আপনার বিল পে করুন। বিল পরিশোধ করলে সিস্টেম আবার চালু হয়ে যাবে।';

const HEADERS = ['ClientID', 'Name', 'Status', 'BannerOn', 'BannerLevel', 'BannerText', 'LockMessage', 'ValidTill', 'GraceDays', 'Contact', 'Note', 'UpdatedAt'];

// ---------------------------------------------------------------------------------------------
//  Setup (ekbar Run korun)
// ---------------------------------------------------------------------------------------------
function setup() {
  var sh = ensureSheet_();
  Logger.log('"' + CLIENTS_SHEET + '" tab ready. Client sonkhya: ' + (sh.getLastRow() - 1));
  Logger.log('Ebar Deploy -> New deployment korun (niche er instruction dekhun).');
}

function ensureSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(CLIENTS_SHEET);
  if (sh) return sh;
  sh = ss.insertSheet(CLIENTS_SHEET);
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
  sh.setFrozenRows(1);
  var v1 = SpreadsheetApp.newDataValidation().requireValueInList(['ON', 'OFF'], true).build();
  var v2 = SpreadsheetApp.newDataValidation().requireValueInList(['YES', 'NO'], true).build();
  var v3 = SpreadsheetApp.newDataValidation().requireValueInList(['danger', 'warn', 'info'], true).build();
  sh.getRange(2, 3, 200, 1).setDataValidation(v1);
  sh.getRange(2, 4, 200, 1).setDataValidation(v2);
  sh.getRange(2, 5, 200, 1).setDataValidation(v3);
  sh.getRange(2, 8, 200, 1).setNumberFormat('yyyy-mm-dd');
  sh.appendRow(['bepari', "Bepari Supplier's", 'ON', 'NO', 'danger', '', '', '', 0, '', '', new Date()]);
  return sh;
}

// ---------------------------------------------------------------------------------------------
//  Helpers
// ---------------------------------------------------------------------------------------------
function sheetTz_() { try { return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || OWNER_TZ; } catch (e) { return OWNER_TZ; } }
function todayIso_() { return Utilities.formatDate(new Date(), OWNER_TZ, 'yyyy-MM-dd'); }
function isoOf_(v) {
  if (v instanceof Date) { return isNaN(v.getTime()) ? '' : Utilities.formatDate(v, sheetTz_(), 'yyyy-MM-dd'); }
  var s = String(v === undefined || v === null ? '' : v).trim();
  var m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) { return m[1] + '-' + (m[2].length === 1 ? '0' : '') + m[2] + '-' + (m[3].length === 1 ? '0' : '') + m[3]; }
  return '';
}
function daysBetween_(fromIso, toIso) {
  var a = fromIso.split('-').map(Number), b = toIso.split('-').map(Number);
  return Math.round((Date.UTC(b[0], b[1] - 1, b[2]) - Date.UTC(a[0], a[1] - 1, a[2])) / 86400000);
}
function bn_(n) {   // number -> Bangla digit
  return String(n).replace(/\d/g, function (d) { return '০১২৩৪৫৬৭৮৯'.charAt(Number(d)); });
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function readClients_() {
  var sh = ensureSheet_();
  var data = sh.getDataRange().getValues();
  var out = [];
  data.slice(1).forEach(function (r, i) {
    var id = String(r[0]).trim();
    if (id === '') return;
    var lvl = String(r[4]).trim().toLowerCase();
    out.push({
      row: i + 2,
      id: id,
      name: String(r[1]).trim(),
      status: String(r[2]).trim().toUpperCase() === 'OFF' ? 'OFF' : 'ON',
      bannerOn: /^(yes|y|true|on|1)$/i.test(String(r[3]).trim()),
      bannerLevel: (lvl === 'warn' || lvl === 'info') ? lvl : 'danger',
      bannerText: String(r[5]),
      lockMsg: String(r[6]),
      validTill: isoOf_(r[7]),
      grace: parseInt(r[8], 10) || 0,
      contact: String(r[9]).trim(),
      note: String(r[10])
    });
  });
  return out;
}
function findClient_(id) {
  var want = String(id).trim().toLowerCase();
  var found = null;
  readClients_().forEach(function (c) { if (c.id.toLowerCase() === want) { found = c; } });
  return found;
}

// ---------------------------------------------------------------------------------------------
//  License hishab (client er page / backend ei jinis pay)
// ---------------------------------------------------------------------------------------------
function licenseFor_(clientId) {
  var c = findClient_(clientId);
  if (!c) {
    return {
      ok: true, client: String(clientId), active: false, reason: 'unknown',
      banner: { show: false, text: '', level: 'danger' },
      lock: { message: 'এই সিস্টেমের লাইসেন্স পাওয়া যায়নি। অনুগ্রহ করে সিস্টেম প্রদানকারীর সাথে যোগাযোগ করুন।', contact: DEFAULT_CONTACT },
      validTill: '', daysLeft: null, serverTime: new Date().toISOString()
    };
  }
  var out = {
    ok: true, client: c.id, name: c.name, active: true, reason: 'ok',
    banner: { show: false, text: '', level: 'warn' },
    lock: { message: c.lockMsg.trim() !== '' ? c.lockMsg : DEFAULT_LOCK_MSG, contact: c.contact !== '' ? c.contact : DEFAULT_CONTACT },
    validTill: c.validTill, daysLeft: null, serverTime: new Date().toISOString()
  };
  if (c.status === 'OFF') { out.active = false; out.reason = 'off'; return out; }

  if (c.validTill !== '') {
    var left = daysBetween_(todayIso_(), c.validTill);    // validTill porjonto cholbe (oi din-o)
    out.daysLeft = left;
    if (left < 0) {
      if (-left > c.grace) { out.active = false; out.reason = 'expired'; return out; }
      out.reason = 'grace';
      out.banner = { show: true, level: 'danger', text: 'আপনার সাবস্ক্রিপশনের মেয়াদ শেষ হয়ে গেছে। সিস্টেম বন্ধ হওয়ার আগে অনুগ্রহ করে এখনই বিল পরিশোধ করুন।' };
    } else if (left <= WARN_DAYS) {
      out.reason = 'warn';
      out.banner = {
        show: true, level: 'warn',
        text: left === 0 ? 'আপনার সাবস্ক্রিপশনের মেয়াদ আজ শেষ হচ্ছে। অনুগ্রহ করে বিল পরিশোধ করুন।'
                         : 'আপনার সাবস্ক্রিপশনের মেয়াদ আর ' + bn_(left) + ' দিন বাকি। অনুগ্রহ করে সময়মতো বিল পরিশোধ করুন।'
      };
    }
  }
  // apni nije je banner likhben seta shobcheye age
  if (c.bannerOn) {
    if (c.bannerText.trim() !== '') { out.banner = { show: true, level: c.bannerLevel, text: c.bannerText }; }
  }
  return out;
}

// ---------------------------------------------------------------------------------------------
//  Web app: public license API  +  private admin page
// ---------------------------------------------------------------------------------------------
function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.page === 'admin') {
    try { assertOwner_(); }
    catch (err) {
      return HtmlService.createHtmlOutput('<div style="font-family:Arial;padding:24px"><h3>Access denied</h3><p>Ei page shudhu owner er <b>"Only myself"</b> deployment theke khola jay.</p></div>');
    }
    return HtmlService.createHtmlOutput(adminHtml_()).setTitle('License Control').addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  if (p.action === 'license') { return json_(licenseFor_(String(p.client || ''))); }
  return json_({ ok: true, msg: 'License server running' });
}

function assertOwner_() {
  var me = Session.getActiveUser().getEmail();
  var owner = Session.getEffectiveUser().getEmail();
  if (!me) { throw new Error('login kora nei'); }
  if (me !== owner) { throw new Error('shudhu owner'); }
}

// ---------------------------------------------------------------------------------------------
//  Admin functions (admin page theke google.script.run diye chole; shobar age owner check)
// ---------------------------------------------------------------------------------------------
function adminList() {
  assertOwner_();
  var list = readClients_().map(function (c) {
    var lic = licenseFor_(c.id);
    c.reason = lic.reason;
    c.active = lic.active;
    c.daysLeft = lic.daysLeft;
    return c;
  });
  return { clients: list, today: todayIso_() };
}

function writeClientRow_(sh, row, c) {
  var vt = '';
  if (c.validTill) { vt = Utilities.parseDate(c.validTill, sheetTz_(), 'yyyy-MM-dd'); }
  sh.getRange(row, 2, 1, 11).setValues([[
    c.name, c.status === 'OFF' ? 'OFF' : 'ON', c.bannerOn ? 'YES' : 'NO',
    (c.bannerLevel === 'warn' || c.bannerLevel === 'info') ? c.bannerLevel : 'danger',
    c.bannerText || '', c.lockMsg || '', vt, parseInt(c.grace, 10) || 0, c.contact || '', c.note || '', new Date()
  ]]);
}

function adminSave(c) {
  assertOwner_();
  var cur = findClient_(c.id);
  if (!cur) { throw new Error('Client pawa jayni: ' + c.id); }
  writeClientRow_(ensureSheet_(), cur.row, c);
  return adminList();
}

function adminSetStatus(id, status) {
  assertOwner_();
  var cur = findClient_(id);
  if (!cur) { throw new Error('Client pawa jayni: ' + id); }
  cur.status = status === 'OFF' ? 'OFF' : 'ON';
  writeClientRow_(ensureSheet_(), cur.row, cur);
  return adminList();
}

function adminAdd(name, id) {
  assertOwner_();
  id = String(id || '').trim();
  name = String(name || '').trim();
  if (!/^[A-Za-z0-9_-]{2,30}$/.test(id)) { throw new Error('ID te shudhu English letter, number, - ba _ (2-30 ta) dewa jabe'); }
  if (name === '') { throw new Error('Client er naam likhun'); }
  if (findClient_(id)) { throw new Error('Ei ID ager e ache'); }
  ensureSheet_().appendRow([id, name, 'ON', 'NO', 'danger', '', '', '', 0, '', '', new Date()]);
  return adminList();
}

function adminDelete(id) {
  assertOwner_();
  var cur = findClient_(id);
  if (!cur) { throw new Error('Client pawa jayni: ' + id); }
  ensureSheet_().deleteRow(cur.row);
  return adminList();
}

// ---------------------------------------------------------------------------------------------
//  Admin page (phone e-o thik moto chole)
// ---------------------------------------------------------------------------------------------
function adminHtml_() {
  return '<!DOCTYPE html><html><head><meta charset="utf-8"><base target="_top"><style>' +
  '*{box-sizing:border-box}body{margin:0;background:#eef1f7;font-family:Arial,Helvetica,sans-serif;color:#222;font-size:15px}' +
  '.top{background:#0b1f4b;color:#fff;padding:14px 16px;display:flex;justify-content:space-between;align-items:center;position:sticky;top:0;z-index:5}' +
  '.top b{font-size:18px}.wrap{max-width:760px;margin:0 auto;padding:12px}' +
  '.card{background:#fff;border-radius:10px;box-shadow:0 2px 8px rgba(0,0,0,.12);padding:14px;margin-bottom:14px}' +
  '.hd{display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap}.hd h3{margin:0;font-size:18px;color:#0b1f4b}.hd small{color:#777}' +
  '.pill{display:inline-block;padding:4px 12px;border-radius:999px;color:#fff;font-weight:700;font-size:13px}' +
  '.g{background:#16a34a}.r{background:#dc2626}.o{background:#ea580c}.y{background:#d49b00}' +
  '.sw{display:flex;gap:10px;margin:12px 0}.sw button{flex:1;border:0;border-radius:8px;padding:14px 6px;font-size:17px;font-weight:700;cursor:pointer;color:#fff;opacity:.45}' +
  '.sw .on{background:#16a34a}.sw .off{background:#dc2626}.sw button.act{opacity:1;box-shadow:0 0 0 3px rgba(0,0,0,.18)}' +
  'label{display:block;font-size:12px;font-weight:700;color:#555;margin:10px 0 4px}' +
  'input[type=text],input[type=date],input[type=number],textarea,select{width:100%;padding:10px;border:1px solid #aaa;border-radius:6px;font:inherit;font-size:16px;background:#fff}' +
  'textarea{min-height:70px;resize:vertical}.row2{display:flex;gap:10px}.row2>div{flex:1}' +
  '.btn{border:0;background:#0b1f4b;color:#fff;border-radius:6px;padding:10px 14px;font-size:14px;font-weight:700;cursor:pointer}.btn.s{padding:7px 10px;font-size:12px;background:#e1e6f3;color:#0b1f4b}.btn.d{background:#b00020}' +
  '.pre{display:flex;gap:6px;flex-wrap:wrap;margin-top:6px}.save{width:100%;margin-top:14px;padding:14px;font-size:16px;background:#16a34a}' +
  '.msg{position:fixed;left:50%;bottom:16px;transform:translateX(-50%);background:#111;color:#fff;padding:10px 18px;border-radius:8px;display:none;z-index:9;max-width:90%}' +
  '.chk{display:flex;align-items:center;gap:8px;margin-top:10px;font-weight:700}.chk input{width:22px;height:22px}' +
  '</style></head><body>' +
  '<div class="top"><b>License Control</b><button class="btn s" onclick="load()">Refresh</button></div>' +
  '<div class="wrap"><div id="list">Loading...</div>' +
  '<div class="card"><div class="hd"><h3>Notun client add korun</h3></div>' +
  '<label>Client er naam</label><input type="text" id="nn" placeholder="Bepari Supplier\'s">' +
  '<label>Client ID (English, chhoto, space chhara)</label><input type="text" id="ni" placeholder="bepari">' +
  '<button class="btn" style="margin-top:12px" onclick="addClient()">Add</button></div></div>' +
  '<div class="msg" id="msg"></div>' +
  '<script>' +
  'var T_BAN=["আপনার ১ মাস পূর্ণ হয়েছে। এখন আপনার বিল পে করুন।","আপনার সাবস্ক্রিপশনের মেয়াদ শেষ হয়ে আসছে। অনুগ্রহ করে সময়মতো বিল পরিশোধ করুন।","আজ বিল পরিশোধ না করলে সিস্টেম বন্ধ হয়ে যাবে।"];' +
  'var T_LOCK=["আপনার ১ মাস পূর্ণ হয়েছে। এখন আপনার বিল পে করুন। বিল পরিশোধ করলে সিস্টেম আবার চালু হবে।","সিস্টেম সাময়িকভাবে বন্ধ আছে। চালু করতে অনুগ্রহ করে বকেয়া বিল পরিশোধ করুন।"];' +
  'var TODAY="";var D={};' +
  'function $(i){return document.getElementById(i)}' +
  'function toast(t,bad){var m=$("msg");m.textContent=t;m.style.background=bad?"#b00020":"#111";m.style.display="block";clearTimeout(window.__t);window.__t=setTimeout(function(){m.style.display="none"},3200)}' +
  'function fail(e){toast((e&&e.message)||String(e),true)}' +
  'function load(){google.script.run.withSuccessHandler(render).withFailureHandler(fail).adminList()}' +
  'function render(r){D={};TODAY=r.today;var box=$("list");box.innerHTML="";' +
  ' if(!r.clients.length){box.textContent="Kono client nei. Niche add korun."}' +
  ' r.clients.forEach(function(c){D[c.id]=c;box.appendChild(card(c))})}' +
  'function el(t,a,h){var e=document.createElement(t);if(a)for(var k in a)e.setAttribute(k,a[k]);if(h!==undefined)e.innerHTML=h;return e}' +
  'function pill(c){var m={ok:["LIVE","g"],warn:["LIVE (meyad shesh hobe)","y"],grace:["GRACE (meyad shesh)","o"],off:["OFF","r"],expired:["BONDHO (meyad shesh)","r"],unknown:["?","r"]}[c.reason]||["?","r"];return \'<span class="pill \'+m[1]+\'">\'+m[0]+\'</span>\'}' +
  'function esc(s){return String(s==null?"":s).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/"/g,"&quot;")}' +
  'function card(c){var d=el("div",{"class":"card"});var id=c.id;' +
  ' d.innerHTML=\'<div class="hd"><div><h3>\'+esc(c.name||id)+\'</h3><small>ID: \'+esc(id)+(c.daysLeft!==null?\' &nbsp;|&nbsp; meyad baki: \'+c.daysLeft+\' din\':\'\')+\'</small></div>\'+pill(c)+\'</div>\'+' +
  ' \'<div class="sw"><button class="on \'+(c.status==="ON"?"act":"")+\'" data-s="ON">SYSTEM ON</button><button class="off \'+(c.status==="OFF"?"act":"")+\'" data-s="OFF">SYSTEM OFF</button></div>\'+' +
  ' \'<div class="chk"><input type="checkbox" class="bon" \'+(c.bannerOn?"checked":"")+\'> Upore Banner dekhan</div>\'+' +
  ' \'<label>Banner er lekha (client er page er upore dekhabe)</label><textarea class="btx">\'+esc(c.bannerText)+\'</textarea>\'+' +
  ' \'<div class="pre" data-p="ban"></div>\'+' +
  ' \'<label>Banner er rong</label><select class="blv"><option value="danger">Lal (bill pay korun)</option><option value="warn">Holud (sotorko)</option><option value="info">Neel (jaanano)</option></select>\'+' +
  ' \'<label>System bondho thakle ja dekhabe (lock screen er lekha)</label><textarea class="lmg">\'+esc(c.lockMsg)+\'</textarea>\'+' +
  ' \'<div class="pre" data-p="lock"></div>\'+' +
  ' \'<div class="row2"><div><label>Meyad shesh hobe (Valid till)</label><input type="date" class="vt" value="\'+esc(c.validTill)+\'"></div><div><label>Grace din (meyad er por)</label><input type="number" class="gr" min="0" value="\'+esc(c.grace)+\'"></div></div>\'+' +
  ' \'<div class="pre"><button class="btn s" data-a="p30">+30 din</button><button class="btn s" data-a="clr">Meyad muchhe din</button></div>\'+' +
  ' \'<label>Lock screen e jogajoger number / lekha</label><input type="text" class="ct" value="\'+esc(c.contact)+\'" placeholder="যোগাযোগ: 01XXXXXXXXX">\'+' +
  ' \'<label>Nijer note (client dekhbe na)</label><input type="text" class="nt" value="\'+esc(c.note)+\'">\'+' +
  ' \'<button class="btn save" data-a="save">Save korun</button>\'+' +
  ' \'<div style="text-align:right;margin-top:10px"><button class="btn s d" data-a="del" style="color:#fff">Client delete</button></div>\';' +
  ' d.querySelector(".blv").value=c.bannerLevel;' +
  ' fillPre(d.querySelector("[data-p=ban]"),T_BAN,".btx",d);fillPre(d.querySelector("[data-p=lock]"),T_LOCK,".lmg",d);' +
  ' d.addEventListener("click",function(e){var s=e.target.getAttribute("data-s"),a=e.target.getAttribute("data-a");' +
  '  if(s){google.script.run.withSuccessHandler(render).withFailureHandler(fail).adminSetStatus(id,s);toast("System "+s+" kora hochhe...")}' +
  '  if(a==="p30"){var b=d.querySelector(".vt").value;if(!b||b<TODAY)b=TODAY;d.querySelector(".vt").value=addDays(b,30)}' +
  '  if(a==="clr"){d.querySelector(".vt").value=""}' +
  '  if(a==="save"){save(d,id)}' +
  '  if(a==="del"){if(confirm("Client "+id+" delete korben?"))google.script.run.withSuccessHandler(render).withFailureHandler(fail).adminDelete(id)}});' +
  ' return d}' +
  'function fillPre(box,arr,sel,d){arr.forEach(function(t,i){var b=el("button",{"class":"btn s","type":"button"},"Lekha "+(i+1));b.onclick=function(){d.querySelector(sel).value=t};box.appendChild(b)})}' +
  'function addDays(iso,n){var p=iso.split("-"),t=new Date(Date.UTC(+p[0],+p[1]-1,+p[2]+n));return t.getUTCFullYear()+"-"+("0"+(t.getUTCMonth()+1)).slice(-2)+"-"+("0"+t.getUTCDate()).slice(-2)}' +
  'function save(d,id){var o=D[id];var c={id:id,name:o.name,status:o.status,bannerOn:d.querySelector(".bon").checked,bannerLevel:d.querySelector(".blv").value,bannerText:d.querySelector(".btx").value,lockMsg:d.querySelector(".lmg").value,validTill:d.querySelector(".vt").value,grace:d.querySelector(".gr").value,contact:d.querySelector(".ct").value,note:d.querySelector(".nt").value};' +
  ' google.script.run.withSuccessHandler(function(r){render(r);toast("Save hoyeche")}).withFailureHandler(fail).adminSave(c);toast("Saving...")}' +
  'function addClient(){google.script.run.withSuccessHandler(function(r){$("nn").value="";$("ni").value="";render(r);toast("Client add hoyeche")}).withFailureHandler(fail).adminAdd($("nn").value,$("ni").value)}' +
  'load();' +
  '</script></body></html>';
}

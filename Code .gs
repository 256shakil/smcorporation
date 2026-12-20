/**
 * INVOICE BACKEND (Google Apps Script)
 *
 * Sheet er column: DATE | Particulars | Vendor Name | Challan | Delivery Qty | Purchase Rate |
 * Purchase Amount | Sales Rate | Sales Amount | Profit/ Loss | Area Name | Bill No | Re Bill
 *
 * Ei script ja use kore:
 *   - "Challan"     -> challan khuje ber korte
 *   - "Sales Rate"  -> invoice er Rate e boshate
 *   - "Particulars", "Area Name", "Delivery Qty" -> ek-i item + ek-i jayga + ek-i rate er challan gulo ek row e jure Quantity er jog korte
 *   - "Bill No"     -> challan er PROTHOM bill er number
 *   - "Re Bill"     -> ek-i challan e DWITIYO (ba tar por) bill hole sei bill er number
 *   - Invoice e rate bodlale oi challan gulor "Sales Rate" o sheet e bodle jay (rate na bodlale jemon chhilo temon thake)
 * (Date ar Area Name shudhu list e dekhanor jonno)
 * Challan Entry section: notun challan sheet e add / edit / delete kore, ar report er jonno sob challan er total dey.
 * "Lists" tab: Item / Vendor / Area / RFL Purchaser er dropdown list (page theke add / edit / delete kora jay).
 */

// !!! Challan data jei tab e ache tar HUBOHU naam !!!
const CHALLAN_SHEET = 'Sheet1';
// Script jodi Sheet theke (Extensions > Apps Script) na khule alada khola hoy, tahole Sheet er URL er
// /d/ ar /edit er majher lomba ID ta ekhane likhun. Na hole faka rakhun.
const SHEET_ID = '';
const BILL_SHEET = 'Bill';   // bill log tab, nijei toiri hoy
const LISTS_SHEET = 'Lists'; // Item / Vendor / Area / RFL Purchaser er dropdown list, nijei toiri hoy
const BILL_PREFIX = '';      // prefix chaile (jemon 'BS-') likhun, na hole faka rakhun
const TZ = 'Asia/Dhaka';

// ===== LICENSE (optional) =====
// Owner er License_Control web app ("Anyone" deployment) er URL. FAKA thakle license check hobe na.
// Owner "SYSTEM OFF" korle / meyad shesh hole ei backend ar kono request e kaj korbe na.
const LICENSE_URL = '';
const LICENSE_CLIENT = 'bepari';

function licenseOk_() {
  if (LICENSE_URL === '') return true;
  var cache = CacheService.getScriptCache();
  var hit = cache.get('lic_ok');
  if (hit !== null) return hit === '1';
  var props = PropertiesService.getScriptProperties();
  var ok;
  try {
    var res = UrlFetchApp.fetch(LICENSE_URL + (LICENSE_URL.indexOf('?') === -1 ? '?' : '&') + 'action=license&client=' + encodeURIComponent(LICENSE_CLIENT), { muteHttpExceptions: true, followRedirects: true });
    var j = JSON.parse(res.getContentText());
    if (!j) throw new Error('bad');
    if (j.client === undefined) throw new Error('bad');
    ok = j.active !== false;
    props.setProperty('lic_last', JSON.stringify({ ok: ok, at: Date.now() }));
  } catch (e) {
    // license server e connect hoyni: ager jana status (kokhono jana na thakle chalu)
    var last = null;
    try { last = JSON.parse(props.getProperty('lic_last') || 'null'); } catch (e2) { last = null; }
    ok = last ? last.ok : true;
  }
  cache.put('lic_ok', ok ? '1' : '0', 120);    // 2 minute cache
  return ok;
}
const LICENSE_BLOCKED = { ok: false, licenseLocked: true, error: 'System license bondho ache. Provider er sathe jogajog korun.' };

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function ss_() {
  return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

// EKBAR EI FUNCTION TA EDITOR THEKE RUN KORUN (permission deya hoy + sheet thik porte pare ki na dekha jay)
function testSetup() {
  var c = readChallan_();
  if (c.error) { Logger.log('ERROR: ' + c.error); return; }
  var count = 0;
  c.data.slice(c.hdr + 1).forEach(function (r) { if (String(r[c.cNo]).trim() !== '') count++; });
  Logger.log('Header row: ' + (c.hdr + 1));
  Logger.log('Challan column: ' + (c.cNo + 1) + ' | Sales Rate column: ' + (c.cRate + 1) +
    ' | Bill No column: ' + (c.cBill + 1) + ' | Re Bill column: ' + (c.cRe + 1));
  Logger.log('Particulars column: ' + (c.cPart + 1) + ' | Delivery Qty column: ' + (c.cQty + 1) + ' | Area Name column: ' + (c.cArea + 1));
  Logger.log('Vendor: ' + (c.cVendor + 1) + ' | Purchase Rate: ' + (c.cPRate + 1) + ' | Purchase Amount: ' + (c.cPAmt + 1) + ' | Sales Amount: ' + (c.cSAmt + 1) + ' | Profit/Loss: ' + (c.cPL + 1) + ' | RFL Purchaser: ' + (c.cRfl + 1));
  Logger.log('Challan paoa gese: ' + count + ' ta');
  Logger.log('Porer Bill Number hobe: ' + nextBill_());
  Logger.log('License check: ' + (LICENSE_URL === '' ? 'bondho (LICENSE_URL faka)' : (licenseOk_() ? 'ON (system chalu)' : 'OFF (system bondho)')));
}

// header er extra space / new line shob thik kore (jemon "Sales \n Rate" -> "sales rate")
function norm_(x) {
  return String(x).replace(/\s+/g, ' ').trim().toLowerCase();
}

function findCol_(headers, names) {
  for (var n = 0; n !== names.length; n++) {
    var i = headers.indexOf(names[n]);
    if (i !== -1) return i;
  }
  return -1;
}

// Challan tab porbe, header row nijei khuje nebe
function readChallan_() {
  var sh = ss_().getSheetByName(CHALLAN_SHEET);
  if (!sh) return { error: '"' + CHALLAN_SHEET + '" naame kono tab pawa jayni. Code.gs er CHALLAN_SHEET e tab er shothik naam din.' };
  var data = sh.getDataRange().getValues();
  var hdr = -1;
  for (var i = 0; i !== Math.min(data.length, 15); i++) {
    var h = data[i].map(norm_);
    if (findCol_(h, ['challan', 'challan no', 'challan number']) !== -1) { hdr = i; break; }
  }
  if (hdr === -1) return { error: '"Challan" naamer column pawa jayni' };
  var headers = data[hdr].map(norm_);
  return {
    sh: sh, data: data, hdr: hdr,
    cNo: findCol_(headers, ['challan', 'challan no', 'challan number']),
    cDate: findCol_(headers, ['date']),
    cArea: findCol_(headers, ['area name', 'area']),
    cPart: findCol_(headers, ['particulars', 'particular', 'item']),
    cQty: findCol_(headers, ['delivery qty', 'delivery quantity', 'delivery qty.']),
    cVendor: findCol_(headers, ['vendor name', 'vendor']),
    cPRate: findCol_(headers, ['purchase rate']),
    cPAmt: findCol_(headers, ['purchase amount']),
    cSAmt: findCol_(headers, ['sales amount', 'sale amount']),
    cPL: findCol_(headers, ['profit/ loss', 'profit/loss', 'profit / loss', 'profit loss']),
    cRfl: findCol_(headers, ['rfl purchaser', 'rfl purchasor', 'rfl']),
    cRate: findCol_(headers, ['sales rate']),
    cBill: findCol_(headers, ['bill no', 'bill number']),
    cRe: findCol_(headers, ['re bill', 're-bill', 'rebill'])
  };
}

function billSheet_() {
  var ss = ss_();
  var sh = ss.getSheetByName(BILL_SHEET);
  if (!sh) {
    sh = ss.insertSheet(BILL_SHEET);
    sh.appendRow(['Bill Number', 'Date', 'Customer', 'Address', 'PO Number', 'Challan No', 'Total', 'Items']);
    sh.setFrozenRows(1);
  }
  return sh;
}

// Ekta cell e ek ba ekadhik number thakte pare (jemon "5, 9"), tar sob theke boro ta ferot dey
function maxNum_(v) {
  var m = String(v).match(/\d+/g);
  var max = 0;
  if (m) {
    m.forEach(function (x) { var n = parseInt(x, 10); if (n > max) max = n; });
  }
  return max;
}

// Notun bill number = (Bill tab + "Bill No" column + "Re Bill" column) er sob theke boro number + 1
function nextBill_() {
  var max = 0;
  var bs = billSheet_().getDataRange().getValues();
  bs.slice(1).forEach(function (r) { var n = maxNum_(r[0]); if (n > max) max = n; });
  var c = readChallan_();
  if (!c.error) {
    c.data.slice(c.hdr + 1).forEach(function (r) {
      if (c.cBill !== -1) { var a = maxNum_(r[c.cBill]); if (a > max) max = a; }
      if (c.cRe !== -1) { var b = maxNum_(r[c.cRe]); if (b > max) max = b; }
    });
  }
  return BILL_PREFIX + (max + 1);
}

function doGet(e) {
  if (!licenseOk_()) return out_(LICENSE_BLOCKED);
  var action = (e && e.parameter && e.parameter.action) || '';
  if (action === 'version') return out_({ ok: true, version: 8 });
  if (action === 'nextbill') return out_({ ok: true, billNo: nextBill_() });
  if (action === 'entries') return out_(getEntries_());
  if (action === 'lists') return out_(getLists_());

  if (action === 'challans') {
    var c = readChallan_();
    if (c.error) return out_({ ok: false, error: c.error });
    var list = [];
    c.data.slice(c.hdr + 1).forEach(function (r) {
      var no = String(r[c.cNo]).trim();
      if (no === '') return;
      var d = c.cDate === -1 ? '' : r[c.cDate];
      if (d instanceof Date) d = Utilities.formatDate(d, TZ, 'dd-MM-yyyy');
      var rate = c.cRate === -1 ? '' : parseFloat(String(r[c.cRate]).replace(/,/g, ''));
      var qty = c.cQty === -1 ? '' : parseFloat(String(r[c.cQty]).replace(/,/g, ''));
      var bill = c.cBill === -1 ? '' : String(r[c.cBill]).trim();
      var re = c.cRe === -1 ? '' : String(r[c.cRe]).trim();
      list.push({
        challan: no,
        date: String(d),
        area: c.cArea === -1 ? '' : String(r[c.cArea]),
        item: c.cPart === -1 ? '' : String(r[c.cPart]).trim(),
        qty: isNaN(qty) ? 0 : qty,
        rate: isNaN(rate) ? '' : rate,
        billed: bill !== '',
        billNo: bill,
        reBill: re
      });
    });
    return out_({ ok: true, challans: list });
  }
  return out_({ ok: true, msg: 'Invoice API running' });
}

// Invoice e rate bodlale oi challan gulor "Sales Rate" sheet e-o bodle dey. Rate na bodlale kichu chhuy na.
// updates = [{ challans: ['60408','60407'], rate: 80 }, ...]    ferot dey: je challan gulor rate bodleche tader list
function applyRates_(updates) {
  var changed = [];
  if (!updates) return changed;
  if (updates.length === 0) return changed;
  var c = readChallan_();
  if (c.error) return changed;
  if (c.cRate === -1) return changed;
  var map = {};
  updates.forEach(function (u) {
    (u.challans || []).forEach(function (ch) { map[String(ch).trim()] = Number(u.rate); });
  });
  c.data.forEach(function (r, i) {
    if (i <= c.hdr) return;
    var ch = String(r[c.cNo]).trim();
    if (map[ch] === undefined) return;
    var nv = map[ch];
    if (isNaN(nv)) return;
    var old = parseFloat(String(r[c.cRate]).replace(/,/g, ''));
    if (!isNaN(old)) { if (Math.abs(old - nv) < 0.0000001) return; }
    c.sh.getRange(i + 1, c.cRate + 1).setValue(nv);
    changed.push(ch);
  });
  return changed;
}

// Cell e thaka bill number gulo alada kore (jemon "5, 9" -> ["5","9"])
function tokens_(v) {
  return String(v).split(/[,\s]+/).map(function (x) { return x.trim(); }).filter(function (x) { return x !== ''; });
}

// Challan sheet e billNo ke shudhu "challans" list er challan gulor sathe jukto rakhe, baki challan theke muchhe dey
//   - list e nei kintu challan e ei number ache -> number muchhe jay
//   - list e ache kintu challan e ei number nei  -> number boshe
// (challan e ekadhik bill thakle: sobcheye chhoto number "Bill No" e, baki gulo "Re Bill" e thake)
function syncChallans_(billNo, challans) {
  var removed = [], added = [], warn = '';
  var c = readChallan_();
  if (c.error) return { error: c.error };
  if (c.cBill === -1) return { removed: removed, added: added, warn: '"Bill No" column pawa jayni' };

  c.data.forEach(function (r, i) {
    if (i <= c.hdr) return;
    var ch = String(r[c.cNo]).trim();
    if (ch === '') return;
    var nums = tokens_(r[c.cBill]);
    if (c.cRe !== -1) nums = nums.concat(tokens_(r[c.cRe]));
    var has = nums.indexOf(billNo) !== -1;
    var want = challans.indexOf(ch) !== -1;
    if (has === want) return;
    if (has) {
      nums = nums.filter(function (x) { return x !== billNo; });
      removed.push(ch);
    } else {
      nums.push(billNo);
      nums.sort(function (a, b) { return maxNum_(a) - maxNum_(b); });
      added.push(ch);
    }
    c.sh.getRange(i + 1, c.cBill + 1).setValue(nums.length !== 0 ? nums[0] : '');
    if (c.cRe !== -1) { c.sh.getRange(i + 1, c.cRe + 1).setValue(nums.slice(1).join(', ')); }
    else if (nums.length > 1) { warn = '"Re Bill" column pawa jayni'; }
  });
  return { removed: removed, added: added, warn: warn };
}

// PURONO invoice edit kore save korle sheet o milie dey (challan bad dile number muchhe jay, jure dile boshe)
function updateBill_(d) {
  var billNo = String(d.billNo).trim();
  var challans = (d.challans || []).map(function (x) { return String(x).trim(); });

  // "Bill" tab e oi bill er row update
  var bsh = billSheet_();
  var bdata = bsh.getDataRange().getValues();
  for (var k = 1; k !== bdata.length; k++) {
    if (String(bdata[k][0]).trim() === billNo) {
      bsh.getRange(k + 1, 2, 1, 7).setValues([[
        d.date || '', d.name || '', d.address || '', d.po || '',
        challans.join(', '), d.total || 0, JSON.stringify(d.items || [])
      ]]);
      break;
    }
  }
  var r = syncChallans_(billNo, challans);
  if (r.error) return { ok: false, error: r.error };
  var rc = applyRates_(d.rateUpdates);
  return { ok: true, billNo: billNo, removed: r.removed, added: r.added, warn: r.warn, ratesChanged: rc };
}

// Invoice DELETE korle: sheet er sob challan theke oi bill er number muchhe jay, "Bill" tab theke row-o jay
function deleteBill_(d) {
  var billNo = String(d.billNo).trim();
  var r = syncChallans_(billNo, []);
  if (r.error) return { ok: false, error: r.error };
  var bsh = billSheet_();
  var bdata = bsh.getDataRange().getValues();
  for (var k = bdata.length - 1; k >= 1; k--) {
    if (String(bdata[k][0]).trim() === billNo) { bsh.deleteRow(k + 1); }
  }
  return { ok: true, billNo: billNo, removed: r.removed, warn: r.warn };
}

// ===== EKBAR CHALANOR JONNO: ager bhul order thik kora =====
// Challan row gulo DATE onujayi (purono theke notun) shajay. Same date er row gulor ager order thake.
// Jemon 15 tarikh er challan 14 tarikh er age boshe thakle, eta chalale thik jaygay chole jabe.
function sortChallanByDate() {
  var c = readChallan_();
  if (c.error) { Logger.log('ERROR: ' + c.error); return; }
  if (c.cDate === -1) { Logger.log('ERROR: DATE column pawa jayni'); return; }
  var lastRow = c.hdr + 1;
  c.data.forEach(function (r, i) {
    if (i > c.hdr) { if (String(r[c.cNo]).trim() !== '') { lastRow = i + 1; } }
  });
  var n = lastRow - (c.hdr + 1);
  if (n < 2) { Logger.log('Sort korar moto row nei'); return; }
  c.sh.getRange(c.hdr + 2, 1, n, c.sh.getLastColumn()).sort({ column: c.cDate + 1, ascending: true });
  Logger.log(n + ' ta challan row date onujayi shajano hoyeche');
}

// ===== EKBAR CHALANOR JONNO =====
// Jodi apni Dashboard theke SOB invoice ager e delete kore thaken ar sheet e number theke gese,
// editor theke ei function ta Run korun. Eta "Bill No" ar "Re Bill" column er SOB number ar "Bill" tab er
// SOB row muchhe dey, tai porer bill number abar 1 theke shuru hobe.
// (Jodi kono invoice ekhono Dashboard e thake, ei function Run korben NA.)
function resetAllBills() {
  var c = readChallan_();
  if (c.error) { Logger.log('ERROR: ' + c.error); return; }
  var n = c.data.length - (c.hdr + 1);
  if (n > 0) {
    if (c.cBill !== -1) { c.sh.getRange(c.hdr + 2, c.cBill + 1, n, 1).clearContent(); }
    if (c.cRe !== -1) { c.sh.getRange(c.hdr + 2, c.cRe + 1, n, 1).clearContent(); }
  }
  var bsh = billSheet_();
  var last = bsh.getLastRow();
  if (last > 1) { bsh.deleteRows(2, last - 1); }
  Logger.log('Reset hoyeche. Porer Bill Number hobe: ' + nextBill_());
}

// ================= CHALLAN ENTRY (sheet e notun challan add / edit / delete + report er data) =================

var MONTHS_ = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
function pad2_(n) { n = String(n); return n.length === 1 ? '0' + n : n; }
function sheetTz_() { try { return ss_().getSpreadsheetTimeZone() || TZ; } catch (e) { return TZ; } }

// Cell er date (Date ba lekha) ke yyyy-MM-dd banay
function dateIso_(v) {
  if (v instanceof Date) {
    return isNaN(v.getTime()) ? '' : Utilities.formatDate(v, sheetTz_(), 'yyyy-MM-dd');
  }
  var s = String(v).trim();
  if (s === '') return '';
  var m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return m[1] + '-' + pad2_(m[2]) + '-' + pad2_(m[3]);
  m = s.match(/^(\d{1,2})[-\/ ]([A-Za-z]+)[-\/ ,]*(\d{4})/);
  if (m) {
    var mi = MONTHS_.indexOf(m[2].slice(0, 3).toLowerCase());
    if (mi !== -1) return m[3] + '-' + pad2_(mi + 1) + '-' + pad2_(m[1]);
  }
  m = s.match(/^(\d{1,2})[-\/](\d{1,2})[-\/](\d{4})/);
  if (m) return m[3] + '-' + pad2_(m[2]) + '-' + pad2_(m[1]);
  return '';
}

function numCell_(r, idx) {
  if (idx === -1) return 0;
  var v = parseFloat(String(r[idx]).replace(/,/g, ''));
  return isNaN(v) ? 0 : v;
}
function strCell_(r, idx) { return idx === -1 ? '' : String(r[idx]).trim(); }

// Report / table er jonno sob challan row
function getEntries_() {
  var c = readChallan_();
  if (c.error) return { ok: false, error: c.error };
  var rows = [];
  c.data.forEach(function (r, i) {
    if (i <= c.hdr) return;
    var no = String(r[c.cNo]).trim();
    if (no === '') return;
    var qty = numCell_(r, c.cQty);
    var pAmt = numCell_(r, c.cPAmt);
    var sRate = numCell_(r, c.cRate);
    var sAmt = numCell_(r, c.cSAmt);
    if (sAmt === 0) { if (qty !== 0) { sAmt = qty * sRate; } }
    var pl = (c.cPL !== -1 && strCell_(r, c.cPL) !== '') ? numCell_(r, c.cPL) : (sAmt - pAmt);
    rows.push({
      row: i + 1,
      date: c.cDate === -1 ? '' : dateIso_(r[c.cDate]),
      item: strCell_(r, c.cPart),
      vendor: strCell_(r, c.cVendor),
      challan: no,
      qty: qty,
      pRate: numCell_(r, c.cPRate),
      pAmt: pAmt,
      sRate: sRate,
      sAmt: sAmt,
      pl: pl,
      area: strCell_(r, c.cArea),
      bill: strCell_(r, c.cBill),
      reBill: strCell_(r, c.cRe),
      rfl: strCell_(r, c.cRfl)
    });
  });
  return { ok: true, rows: rows };
}

// ================= DROPDOWN LISTS (Item / Vendor / Area / RFL Purchaser) =================
// "Lists" tab e 4 ta column: Particulars | Vendor Name | Area Name | RFL Purchaser
var LIST_HEADERS_ = ['Particulars', 'Vendor Name', 'Area Name', 'RFL Purchaser'];
var LIST_KEYS_ = ['item', 'vendor', 'area', 'rfl'];

function uniqSorted_(arr) {
  var seen = {}, out = [];
  arr.forEach(function (v) {
    v = String(v === undefined || v === null ? '' : v).trim();
    if (v === '') return;
    var k = v.toLowerCase();
    if (seen[k]) return;
    seen[k] = true;
    out.push(v);
  });
  out.sort(function (a, b) { return a.toLowerCase().localeCompare(b.toLowerCase()); });
  return out;
}

function writeLists_(lists) {
  var ss = ss_();
  var sh = ss.getSheetByName(LISTS_SHEET) || ss.insertSheet(LISTS_SHEET);
  sh.clearContents();
  var n = 0;
  LIST_KEYS_.forEach(function (k) { if (lists[k].length > n) n = lists[k].length; });
  var out = [LIST_HEADERS_];
  for (var i = 0; i !== n; i++) {
    out.push(LIST_KEYS_.map(function (k) { return lists[k][i] === undefined ? '' : lists[k][i]; }));
  }
  sh.getRange(1, 1, out.length, 4).setValues(out);
  sh.setFrozenRows(1);
}

function getLists_() {
  var sh = ss_().getSheetByName(LISTS_SHEET);
  var lists = { item: [], vendor: [], area: [], rfl: [] };
  if (!sh) {
    // prothombar: challan sheet er ager entry theke list baniye nei
    var e = getEntries_();
    if (e.ok) {
      e.rows.forEach(function (x) { LIST_KEYS_.forEach(function (k) { if (x[k]) { lists[k].push(x[k]); } }); });
    }
    LIST_KEYS_.forEach(function (k) { lists[k] = uniqSorted_(lists[k]); });
    writeLists_(lists);
    return { ok: true, lists: lists, seeded: true };
  }
  var data = sh.getDataRange().getValues();
  data.slice(1).forEach(function (r) {
    LIST_KEYS_.forEach(function (k, ci) { lists[k].push(r[ci]); });
  });
  LIST_KEYS_.forEach(function (k) { lists[k] = uniqSorted_(lists[k]); });
  return { ok: true, lists: lists };
}

function saveLists_(d) {
  var src = d.lists || {};
  var lists = {};
  LIST_KEYS_.forEach(function (k) { lists[k] = uniqSorted_(Array.isArray(src[k]) ? src[k] : []); });
  writeLists_(lists);
  return { ok: true, lists: lists };
}

// Notun challan add (isUpdate = false) ba purono challan edit (isUpdate = true)
function saveChallan_(d, isUpdate) {
  var c = readChallan_();
  if (c.error) return { ok: false, error: c.error };
  var need = [['cNo', 'Challan'], ['cDate', 'DATE'], ['cPart', 'Particulars'], ['cQty', 'Delivery Qty'], ['cPAmt', 'Purchase Amount'], ['cRate', 'Sales Rate']];
  var miss = need.filter(function (x) { return c[x[0]] === -1; }).map(function (x) { return x[1]; });
  if (miss.length !== 0) return { ok: false, error: 'Sheet e ei column pawa jayni: ' + miss.join(', ') };

  var challan = String(d.challan || '').trim();
  var orig = String(d.origChallan || '').trim();
  if (challan === '') return { ok: false, error: 'Challan number likhun' };
  var qty = Number(d.qty), pAmt = Number(d.pAmt), sRate = Number(d.sRate);
  if (!(qty > 0)) return { ok: false, error: 'Delivery Qty likhun' };
  if (isNaN(pAmt)) pAmt = 0;
  if (isNaN(sRate)) sRate = 0;
  var tz = sheetTz_();
  var dt;
  try { dt = Utilities.parseDate(String(d.date), tz, 'yyyy-MM-dd'); } catch (e) { return { ok: false, error: 'Date thik na' }; }

  var newIso = String(d.date);
  var target = -1, dup = -1, lastRow = c.hdr + 1, insertBefore = -1;
  c.data.forEach(function (r, i) {
    if (i <= c.hdr) return;
    var no = String(r[c.cNo]).trim();
    if (no === '') return;
    lastRow = i + 1;                                   // sheshe jei row te challan ache
    if (isUpdate) { if (no === orig) { target = i + 1; } }
    if (no === challan) { if (!isUpdate || no !== orig) { dup = i + 1; } }
    if (!isUpdate) {
      // notun challan: tar date er cheye BORO date er prothom row er age boshbe (tahole date onujayi serial thake)
      if (insertBefore === -1) {
        var di = dateIso_(r[c.cDate]);
        if (di !== '') { if (di > newIso) { insertBefore = i + 1; } }
      }
    }
  });
  if (dup !== -1) return { ok: false, error: 'Challan ' + challan + ' ager e sheet e ache (row ' + dup + ')' };

  var sh = c.sh;
  var row;
  var tmplRow = lastRow;
  if (isUpdate) {
    if (target === -1) return { ok: false, error: 'Purono challan ' + orig + ' sheet e pawa jayni' };
    var tr = c.data[target - 1];
    var billed = (strCell_(tr, c.cBill) !== '') || (strCell_(tr, c.cRe) !== '');
    if (billed) { if (challan !== orig) return { ok: false, error: 'Ei challan e bill hoye gese, tai challan number bodlano jabe na' }; }
    row = target;
  } else {
    var hasData = lastRow > c.hdr + 1;
    var afterRow = insertBefore === -1 ? lastRow : insertBefore - 1;
    if (afterRow < c.hdr + 1) { afterRow = c.hdr + 1; }
    sh.insertRowAfter(afterRow);    // jaygamoto notun row; sheet er sheshe totals thakleo ota niche chole jabe
    row = afterRow + 1;
    if (hasData) {
      tmplRow = afterRow > c.hdr + 1 ? afterRow : afterRow + 2;     // formula / format kothay theke nebe
      if (afterRow <= c.hdr + 1) {
        // sobar upore boshle header er format na, niche-r challan row er format copy
        var nc = sh.getLastColumn();
        sh.getRange(tmplRow, 1, 1, nc).copyTo(sh.getRange(row, 1, 1, nc), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      }
    } else { tmplRow = -1; }
  }

  var sAmt = Math.round(qty * sRate * 100) / 100;
  var pRate = pAmt / qty;
  var pl = Math.round((sAmt - pAmt) * 100) / 100;

  function put(col, val, useFormula) {
    if (col === -1) return;
    var cell = sh.getRange(row, col + 1);
    if (useFormula) {
      if (isUpdate) { if (cell.getFormula() !== '') return; }         // sheet er formula thakle ota-i thakbe
      else {
        var f = tmplRow === -1 ? '' : sh.getRange(tmplRow, col + 1).getFormulaR1C1();   // pashe-r row er formula copy
        if (f !== '') { cell.setFormulaR1C1(f); return; }
      }
    }
    cell.setValue(val);
  }
  put(c.cDate, dt, false);
  put(c.cPart, String(d.item || '').trim(), false);
  put(c.cVendor, String(d.vendor || '').trim(), false);
  put(c.cNo, isNaN(Number(challan)) ? challan : Number(challan), false);
  put(c.cQty, qty, false);
  put(c.cPAmt, pAmt, false);
  put(c.cRate, sRate, false);
  put(c.cArea, String(d.area || '').trim(), false);
  put(c.cRfl, String(d.rfl || '').trim(), false);
  put(c.cPRate, pRate, true);      // Purchase Rate  = Purchase Amount / Delivery Qty
  put(c.cSAmt, sAmt, true);        // Sales Amount   = Delivery Qty x Sales Rate
  put(c.cPL, pl, true);            // Profit / Loss  = Sales Amount - Purchase Amount
  return { ok: true, row: row, challan: challan };
}

// Challan entry delete (bill hoye gele delete hobe na)
function deleteChallan_(d) {
  var c = readChallan_();
  if (c.error) return { ok: false, error: c.error };
  var challan = String(d.challan || '').trim();
  var rowsFound = [];
  c.data.forEach(function (r, i) {
    if (i <= c.hdr) return;
    if (String(r[c.cNo]).trim() !== challan) return;
    var b = strCell_(r, c.cBill), re = strCell_(r, c.cRe);
    if (b !== '' || re !== '') { rowsFound.push({ billed: true, bill: b, re: re }); }
    else { rowsFound.push({ billed: false, row: i + 1 }); }
  });
  if (rowsFound.length === 0) return { ok: false, error: 'Challan ' + challan + ' sheet e pawa jayni' };
  var blocked = rowsFound.filter(function (x) { return x.billed; });
  if (blocked.length !== 0) {
    return { ok: false, error: 'Challan ' + challan + ' e bill hoye gese (Bill #' + blocked[0].bill + '). Age invoice theke challan ta bad din, tarpor delete korun.' };
  }
  rowsFound.map(function (x) { return x.row; }).sort(function (a, b) { return b - a; }).forEach(function (rw) { c.sh.deleteRow(rw); });
  return { ok: true, challan: challan };
}

function doPost(e) {
  if (!licenseOk_()) return out_(LICENSE_BLOCKED);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var d = JSON.parse(e.postData.contents);
    if (d.mode === 'update') { return out_(updateBill_(d)); }   // purono invoice edit kora hole
    if (d.mode === 'delete') { return out_(deleteBill_(d)); }   // invoice delete kora hole
    if (d.mode === 'saveLists') { return out_(saveLists_(d)); }                // dropdown list save
    if (d.mode === 'addChallan') { return out_(saveChallan_(d, false)); }      // notun challan entry
    if (d.mode === 'updateChallan') { return out_(saveChallan_(d, true)); }    // challan entry edit
    if (d.mode === 'deleteChallan') { return out_(deleteChallan_(d)); }        // challan entry delete
    var billNo = nextBill_();
    billSheet_().appendRow([
      billNo, d.date || '', d.name || '', d.address || '', d.po || '',
      (d.challans || []).join(', '), d.total || 0, JSON.stringify(d.items || [])
    ]);

    // Challan er pashe number boshano:
    //   - "Bill No" faka hole  -> ei bill er number "Bill No" e
    //   - "Bill No" e age thekei number thakle (mane ei challan e ager bill hoyeche) -> "Re Bill" e
    var rebilled = [];
    var warn = '';
    var c = readChallan_();
    if (!c.error) {
      if (c.cBill !== -1) {
        var wanted = (d.challans || []).map(function (x) { return String(x).trim(); });
        var billCells = [];
        var reCellsEmpty = [];
        c.data.forEach(function (r, i) {
          if (i <= c.hdr) return;
          var ch = String(r[c.cNo]).trim();
          if (wanted.indexOf(ch) === -1) return;
          var existing = String(r[c.cBill]).trim();
          if (existing === '') {
            billCells.push(c.sh.getRange(i + 1, c.cBill + 1).getA1Notation());
          } else if (c.cRe === -1) {
            warn = '"Re Bill" column pawa jayni';
          } else {
            rebilled.push(ch);
            var reExisting = String(r[c.cRe]).trim();
            var cell = c.sh.getRange(i + 1, c.cRe + 1);
            if (reExisting === '') { reCellsEmpty.push(cell.getA1Notation()); }
            else { cell.setValue(reExisting + ', ' + billNo); }   // 3rd/4th bill hole ager number er pashe jure dey
          }
        });
        if (billCells.length !== 0) c.sh.getRangeList(billCells).setValue(billNo);
        if (reCellsEmpty.length !== 0) c.sh.getRangeList(reCellsEmpty).setValue(billNo);
      }
    }
    var ratesChanged = applyRates_(d.rateUpdates);
    return out_({ ok: true, billNo: billNo, rebilled: rebilled, warn: warn, ratesChanged: ratesChanged });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

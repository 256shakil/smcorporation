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
const BILL_FIRST = 101;   // notun invoice number ei number theke shuru hoy (101, 102, 103...). Age 101 er beshi number thakle tar por theke cholbe
const TZ = 'Asia/Dhaka';

// ===== LICENSE (optional) =====
// Owner er License_Control web app ("Anyone" deployment) er URL. FAKA thakle license check hobe na.
// Owner "SYSTEM OFF" korle / meyad shesh hole ei backend ar kono request e kaj korbe na.
const LICENSE_URL = 'https://script.google.com/macros/s/AKfycbxMNwg3u4qsa2mtyQ7FqAL05IhJ67RlB5KNHRlAp2isgtcfE8bikAzz_goz-_TQNrglgg/exec';
const LICENSE_CLIENT = 'smcorpo';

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
const LICENSE_BLOCKED = { ok: false, licenseLocked: true, error: 'The system license is disabled. Contact your provider.' };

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
  Logger.log('Next Bill Number: ' + nextBill_());
  Logger.log('License check: ' + (LICENSE_URL === '' ? 'off (LICENSE_URL is empty)' : (licenseOk_() ? 'ON (system chalu)' : 'OFF (system disabled)')));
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
  if (!sh) return { error: '"' + CHALLAN_SHEET + '" tab not found. Set the correct tab name in CHALLAN_SHEET in Code.gs.' };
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
    cRe: findCol_(headers, ['re bill', 're-bill', 'rebill']),
    cPo: findCol_(headers, ['po no', 'po no.', 'po number', 'po']),
    cCust: findCol_(headers, ['customer name', 'customer'])
  };
}

// PO No / Customer Name column sheet e na thakle header row er shesh e nije toiri hoy
function ensureCol_(c, key, title) {
  if (c[key] !== -1) return;
  var sh = c.sh, col = sh.getLastColumn() + 1;
  if (col > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), 1);
  if (col > 1) sh.getRange(c.hdr + 1, col - 1).copyTo(sh.getRange(c.hdr + 1, col), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  sh.getRange(c.hdr + 1, col).setValue(title);
  c[key] = col - 1;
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
  var max = BILL_FIRST - 1;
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

// ================= VENDOR PAYMENT ("Vendor Payment" tab, nijei toiri hoy) =================
const PAY_SHEET = 'Vendor Payment';
var PAY_HEAD_ = ['ID', 'Date', 'Vendor Name', 'Amount', 'Method', 'Bank / Note', 'Vendor Bank', 'Vendor A/C No', 'Paid From A/C'];

function paySheet_() {
  var ss = ss_();
  var sh = ss.getSheetByName(PAY_SHEET);
  if (!sh) {
    sh = ss.insertSheet(PAY_SHEET);
    sh.appendRow(PAY_HEAD_);
    sh.setFrozenRows(1);
  }
  return sh;
}

function getPayments_() {
  var rows = paySheet_().getDataRange().getValues().slice(1).map(function (r) {
    return { id: String(r[0]), date: dateIso_(r[1]), vendor: String(r[2]).trim(), amount: numCell_(r, 3), method: String(r[4]), note: String(r[5]), vbank: String(r[6] || ''), vacc: String(r[7] || ''), acno: String(r[8] || '') };
  }).filter(function (x) { return x.vendor !== ''; });
  rows.sort(function (a, b) { return b.date.localeCompare(a.date); });
  return { ok: true, payments: rows };
}

function addPayment_(d) {
  var vendor = String(d.vendor || '').trim(), amount = Number(d.amount), id = String(d.id || '');
  if (!id || !vendor || !(amount > 0)) return { ok: false, error: 'Enter vendor and amount' };
  var sh = paySheet_();
  var dup = sh.getDataRange().getValues().some(function (r) { return String(r[0]) === id; });
  if (!dup) {
    var row = sh.getLastRow() + 1;
    if (sh.getRange(1, 9).getValue() === '') sh.getRange(1, 7, 1, 3).setValues([['Vendor Bank', 'Vendor A/C No', 'Paid From A/C']]);
    sh.getRange(row, 1, 1, 9).setNumberFormats([['@', '@', '@', '#,##0.00', '@', '@', '@', '@', '@']])
      .setValues([[id, String(d.date || ''), vendor, amount, String(d.method || ''), String(d.note || ''), String(d.vbank || ''), String(d.vacc || ''), String(d.acno || '')]]);
  }
  buildMonth_(String(d.date || '').slice(0, 7));
  return { ok: true };
}

function deletePayment_(d) {
  var sh = paySheet_();
  var data = sh.getDataRange().getValues();
  for (var i = data.length - 1; i >= 1; i--) {
    if (String(data[i][0]) === String(d.id)) { var month = dateIso_(data[i][1]).slice(0, 7); softDelete_(sh, [i + 1], 'Vendor Payment'); buildMonth_(month); }
  }
  return { ok: true };
}

// ================= PAD / QUOTATION ("Quotations" tab, nijei toiri hoy) =================
function quoteSheet_() {
  var ss = ss_();
  var sh = ss.getSheetByName('Quotations');
  if (!sh) {
    sh = ss.insertSheet('Quotations');
    sh.appendRow(['ID', 'Date', 'To', 'Subject', 'Total', 'Data', 'Updated']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function getQuotes_() {
  var rows = quoteSheet_().getDataRange().getDisplayValues().slice(1).filter(function (r) { return r[0] !== ''; }).map(function (r) {
    return { id: r[0], date: r[1], to: r[2], subject: r[3], total: Number(r[4]) || 0, data: r[5], updated: r[6] };
  });
  rows.sort(function (a, b) { return b.updated.localeCompare(a.updated); });
  return { ok: true, quotes: rows };
}

// save = notun hole add, ID age thakle oi row update
function saveQuote_(d, remove) {
  var sh = quoteSheet_(), id = String(d.id || '');
  if (!id) return { ok: false, error: 'Missing ID' };
  var at = sh.getDataRange().getDisplayValues().map(function (r) { return r[0]; }).indexOf(id);
  if (remove) { if (at > 0) softDelete_(sh, [at + 1], 'Quotation'); return { ok: true }; }
  var row = at > 0 ? at + 1 : sh.getLastRow() + 1;
  var vals = [id, d.date, d.to, d.subject, Number(d.total) || 0, d.data, Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss')];
  sh.getRange(row, 1, 1, 7).setNumberFormat('@').setValues([vals.map(function (v) { return String(v === undefined ? '' : v); })]);
  return { ok: true };
}

// ================= DIARY (sob entry "Diary Data" tab e; proti maser alada tab nijei toiri hoy) =================
var DIARY_IN_ = { recv: '', loanRecv: 'Loan: ', loanTaken: 'Loan nilam: ', loanBack: 'Loan ferot pelam: ' };
var DIARY_OUT_ = { loanGiven: 'Loan given: ', loanPaid: 'Loan repaid: ', other: '' };

function diaryData_() {
  var ss = ss_();
  var sh = ss.getSheetByName('Diary Data');
  if (!sh) {
    sh = ss.insertSheet('Diary Data');
    sh.appendRow(['ID', 'Date', 'Type', 'Detail', 'Method', 'Amount', 'Head', 'Extra']);
    sh.setFrozenRows(1);
  }
  return sh;
}

// Diary entry + Vendor Payment tab er sob payment (vendor payment dui bar likhte hoy na)
function diaryRows_() {
  var rows = diaryData_().getDataRange().getValues().slice(1).filter(function (r) { return r[0] !== ''; }).map(function (r) {
    var ex = null;
    try { ex = r[7] ? JSON.parse(String(r[7])) : null; } catch (e) { ex = null; }
    return { id: String(r[0]), date: dateIso_(r[1]), type: String(r[2]), detail: String(r[3]), method: String(r[4]), amount: numCell_(r, 5), head: String(r[6] || ''), extra: ex };
  });
  getPayments_().payments.forEach(function (p) {
    rows.push({ id: p.id, date: p.date, type: 'vendor', detail: p.vendor + (p.note ? ' - ' + p.note : ''), method: p.method, amount: p.amount, vbank: p.vbank, vacc: p.vacc, acno: p.acno });
  });
  rows.sort(function (a, b) { return a.date.localeCompare(b.date); });
  return rows;
}

// Proti bochhorer jonno alada "Diary 2026", "Diary 2027" spreadsheet; tar bhitore proti masher alada tab
function diaryBook_(year) {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('DIARYSS_' + year), ss = null, fresh = false;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('Diary ' + year);
    p.setProperty('DIARYSS_' + year, ss.getId());
    p.setProperty('DIARYURL_' + year, ss.getUrl());
    fresh = true;
  }
  return { ss: ss, fresh: fresh };
}

function diaryLinks_() {
  var props = PropertiesService.getScriptProperties().getProperties(), out = {};
  Object.keys(props).forEach(function (k) { if (k.indexOf('DIARYURL_') === 0) out[k.slice(9)] = props[k]; });
  return out;
}

// Ekbar chalan: ager sob diary entry nutun "Diary YYYY" file e chole jabe
function rebuildAllDiary() {
  var rows = diaryRows_(), seen = {};
  rows.forEach(function (x) { var m = x.date.slice(0, 7); if (/^\d{4}-\d{2}$/.test(m) && !seen[m]) { seen[m] = 1; buildMonth_(m, rows, true); } });
}

function buildMonth_(month, rowsOpt, noBackfill) {
  if (!/^\d{4}-\d{2}$/.test(month)) return;
  var year = month.slice(0, 4), mi = Number(month.slice(5)) - 1, book = diaryBook_(year), ss = book.ss;
  var name = MONTHS_[mi].toUpperCase() + '-' + year;
  var sh = ss.getSheetByName(name);
  if (!sh) {
    var pos = 0;
    ss.getSheets().forEach(function (t) {
      var m = t.getName().match(/^([A-Z]{3})-\d{4}$/);
      if (m && MONTHS_.indexOf(m[1].toLowerCase()) < mi) pos++;
    });
    sh = ss.insertSheet(name, Math.min(pos, ss.getSheets().length));
  }
  var all = rowsOpt || diaryRows_();
  var cols = [[], [], [], []], total = [0, 0, 0, 0];
  all.forEach(function (x) {
    if (x.date.slice(0, 7) !== month) return;
    var k = DIARY_IN_[x.type] !== undefined ? 0 : (x.type === 'vendor' || x.type === 'material') ? 1 : x.type === 'office' ? 2 : 3;
    var prefix = k === 0 ? DIARY_IN_[x.type] : k === 3 ? (DIARY_OUT_[x.type] || '') : '';
    cols[k].push([x.date.split('-').reverse().join('-'), prefix + (x.head ? '[' + x.head + '] ' : '') + x.detail + ' (' + x.method + ')' + (x.vacc ? ' [Vendor A/C: ' + x.vbank + ' ' + x.vacc + ']' : '') + (x.acno ? ' [Paid from A/C ' + x.acno + ']' : ''), x.amount]);
    total[k] += x.amount;
  });
  var out = [['Rcvd Date', 'Received From Bank/Others', 'Amount', 'Date', 'Material Purchase/Vendor Payment', 'Amount', 'Date', 'Office Cost', 'Amount', 'Date', 'Others/Loan', 'Amount']];
  var n = Math.max(cols[0].length, cols[1].length, cols[2].length, cols[3].length);
  for (var i = 0; i < n; i++) {
    out.push([].concat.apply([], cols.map(function (c) { return c[i] || ['', '', '']; })));
  }
  out.push([].concat.apply([], total.map(function (t) { return ['', 'Total', t]; })));
  sh.clear();
  sh.getRange(1, 1, out.length, 12).setNumberFormat('@').setValues(out).setBorder(true, true, true, true, true, true);
  [3, 6, 9, 12].forEach(function (c) { if (out.length > 1) sh.getRange(2, c, out.length - 1, 1).setNumberFormat('#,##0.00').setValues(out.slice(1).map(function (r) { return [r[c - 1]]; })); });
  sh.getRange(1, 1, 1, 12).setFontWeight('bold').setBackground('#56286B').setFontColor('#ffffff').setWrap(true);
  sh.getRange(out.length, 1, 1, 12).setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.setColumnWidths(1, 12, 110);
  [2, 5, 8, 11].forEach(function (c) { sh.setColumnWidth(c, 220); });
  var blank = ss.getSheetByName('Sheet1');
  if (blank && ss.getSheets().length > 1) ss.deleteSheet(blank);
  // notun bochhorer file prothom bar toiri hole, oi bochhorer ager entry gulor mas-o tulte dei
  if (book.fresh && !noBackfill) {
    var seen = {}; seen[month] = 1;
    all.forEach(function (x) { var m = x.date.slice(0, 7); if (m.slice(0, 4) === year && /^\d{4}-\d{2}$/.test(m) && !seen[m]) { seen[m] = 1; buildMonth_(m, all, true); } });
  }
}

function saveDiary_(d, remove) {
  var sh = diaryData_(), id = String(d.id || '');
  if (!id) return { ok: false, error: 'Missing ID' };
  var data = sh.getDataRange().getValues();
  var at = data.map(function (r) { return String(r[0]); }).indexOf(id);
  if (remove) {
    if (at > 0) { var month = dateIso_(data[at][1]).slice(0, 7); softDelete_(sh, [at + 1], 'Diary'); buildMonth_(month); }
    return { ok: true };
  }
  var amount = Number(d.amount);
  if (!(amount > 0) || !d.date) return { ok: false, error: 'Enter date and amount' };
  if (at < 0) {
    sh.getRange(sh.getLastRow() + 1, 1, 1, 8).setNumberFormats([['@', '@', '@', '@', '@', '#,##0.00', '@', '@']])
      .setValues([[id, String(d.date), String(d.type), String(d.detail || ''), String(d.method || ''), amount, String(d.head || ''), d.extra ? JSON.stringify(d.extra) : '']]);
  }
  buildMonth_(String(d.date).slice(0, 7));
  return { ok: true };
}

// ================= BANK LIST ("Banks" tab) =================
function getBanks_() {
  var sh = ss_().getSheetByName('Banks');
  var banks = sh ? sh.getDataRange().getValues().slice(1).map(function (r) { return String(r[0]).trim(); }) : [];
  return { ok: true, saved: !!sh, banks: uniqSorted_(banks) };
}

function saveBanks_(d) {
  var ss = ss_();
  var sh = ss.getSheetByName('Banks') || ss.insertSheet('Banks');
  var out = [['Bank Name']].concat(uniqSorted_(d.banks || []).map(function (b) { return [b]; }));
  sh.clearContents();
  sh.getRange(1, 1, out.length, 1).setNumberFormat('@').setValues(out);
  return { ok: true };
}

// ================= BILL REPORT ("Bill Receipts" tab, nijei toiri hoy) =================
function receiptSheet_() {
  var ss = ss_();
  var sh = ss.getSheetByName('Bill Receipts');
  if (!sh) {
    sh = ss.insertSheet('Bill Receipts');
    sh.appendRow(['Group ID', 'Received Date', 'Bill No', 'Amount', 'Method']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function getReceipts_() {
  var rows = receiptSheet_().getDataRange().getValues().slice(1).filter(function (r) { return r[0] !== ''; }).map(function (r) {
    return { group: String(r[0]), date: dateIso_(r[1]), bill: String(r[2]).trim(), amount: numCell_(r, 3), method: String(r[4] || 'Cash') };
  });
  return { ok: true, receipts: rows };
}

// ekta payment (group) e onek bill: items = [{bill, amount}]
function saveReceipt_(d) {
  var group = String(d.group || ''), items = d.items || [];
  if (!group || !d.date || !items.length) return { ok: false, error: 'Enter date and bill amounts' };
  var sh = receiptSheet_();
  var dup = sh.getDataRange().getValues().some(function (r) { return String(r[0]) === group; });
  if (!dup) {
    var rows = items.map(function (x) { return [group, String(d.date), String(x.bill), Number(x.amount) || 0, String(d.method || 'Cash')]; });
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, 5).setNumberFormats(rows.map(function () { return ['@', '@', '@', '#,##0.00', '@']; })).setValues(rows);
  }
  return { ok: true };
}

function deleteReceipt_(d) {
  var sh = receiptSheet_(), data = sh.getDataRange().getValues(), rows = [], bills = [], total = 0;
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(d.group)) { rows.push(i + 1); bills.push(data[i][2]); total += Number(data[i][3]) || 0; }
  }
  if (rows.length) softDelete_(sh, rows, 'Bill Payment', 'Bills ' + bills.join(', ') + ' - ' + total.toFixed(2));
  return { ok: true };
}

// ================= ACCOUNTS ("Accounts Data" ar "Investors" tab, nijei toiri hoy) =================
function accSheet_() {
  var ss = ss_();
  var sh = ss.getSheetByName('Accounts Data');
  if (!sh) {
    sh = ss.insertSheet('Accounts Data');
    sh.appendRow(['ID', 'Date', 'Type', 'Head', 'Party', 'Method', 'Amount', 'Note']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function invSheet_() {
  var ss = ss_();
  var sh = ss.getSheetByName('Investors');
  if (!sh) {
    sh = ss.insertSheet('Investors');
    sh.appendRow(['ID', 'Investor Name', 'Profit Share %']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function getAccounts_() {
  var acc = accSheet_().getDataRange().getValues().slice(1).filter(function (r) { return r[0] !== ''; }).map(function (r) {
    return { id: String(r[0]), date: dateIso_(r[1]), type: String(r[2]), head: String(r[3]), party: String(r[4]), method: String(r[5] || 'Cash'), amount: numCell_(r, 6), note: String(r[7]) };
  });
  var inv = invSheet_().getDataRange().getValues().slice(1).filter(function (r) { return r[0] !== ''; }).map(function (r) {
    return { id: String(r[0]), name: String(r[1]).trim(), share: numCell_(r, 2) };
  });
  return { ok: true, acc: acc, investors: inv };
}

function saveAcc_(d) {
  var amount = Number(d.amount), id = String(d.id || '');
  if (!id || !d.date || !d.type || !(amount > 0)) return { ok: false, error: 'Enter date, type and amount' };
  var sh = accSheet_();
  if (!sh.getDataRange().getValues().some(function (r) { return String(r[0]) === id; })) {
    sh.getRange(sh.getLastRow() + 1, 1, 1, 8).setNumberFormats([['@', '@', '@', '@', '@', '@', '#,##0.00', '@']])
      .setValues([[id, String(d.date), String(d.type), String(d.head || ''), String(d.party || ''), String(d.method || 'Cash'), amount, String(d.note || '')]]);
  }
  return { ok: true };
}

function updateAcc_(d) {
  var amount = Number(d.amount), id = String(d.id || '');
  if (!id || !d.date || !d.type || !(amount > 0)) return { ok: false, error: 'Enter date, type and amount' };
  var sh = accSheet_(), data = sh.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === id) {
      sh.getRange(i + 1, 1, 1, 8).setNumberFormats([['@', '@', '@', '@', '@', '@', '#,##0.00', '@']])
        .setValues([[id, String(d.date), String(d.type), String(d.head || ''), String(d.party || ''), String(d.method || 'Cash'), amount, String(d.note || '')]]);
      return { ok: true };
    }
  }
  return { ok: false, error: 'This entry was not found (it may have been deleted)' };
}

function deleteRowById_(sh, id) {
  var data = sh.getDataRange().getValues(), rows = [];
  for (var i = 1; i < data.length; i++) if (String(data[i][0]) === String(id)) rows.push(i + 1);
  var type = { 'Accounts Data': 'Accounts Entry', 'Investors': 'Investor', 'PO Orders': 'PO Order', 'Vendor Accounts': 'Vendor Account', 'Bank Accounts': 'Bank Account' }[sh.getName()] || sh.getName();
  if (rows.length) softDelete_(sh, rows, type);
  return { ok: true };
}

function saveInvestor_(d) {
  var name = String(d.name || '').trim(), id = String(d.id || '');
  if (!id || !name) return { ok: false, error: 'Enter investor name' };
  var sh = invSheet_(), data = sh.getDataRange().getValues(), at = -1;
  data.forEach(function (r, i) { if (i > 0 && String(r[0]) === id) at = i + 1; });
  var row = at > 0 ? at : sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, 3).setNumberFormats([['@', '@', '0.00']]).setValues([[id, name, Number(d.share) || 0]]);
  return { ok: true };
}

// ================= FINANCIAL REPORTS (alada "Financial Reports" spreadsheet, proti mase alada tab) =================
function saveReport_(d) {
  var name = String(d.name || '').trim().slice(0, 90), secs = d.sections || [];
  if (!name || !secs.length) return { ok: false, error: 'Nothing to save' };
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('FRID'), ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) { ss = SpreadsheetApp.create('Financial Reports'); p.setProperty('FRID', ss.getId()); }
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clear();
  var r = 1;
  secs.forEach(function (sec) {
    sh.getRange(r, 1).setValue(String(sec.title)).setFontWeight('bold').setFontSize(12).setFontColor('#ffffff').setBackground('#56286B');
    r++;
    var rows = sec.rows || [];
    if (rows.length) {
      var w = 1;
      rows.forEach(function (x) { if (x.length > w) w = x.length; });
      rows = rows.map(function (x) { var y = x.slice(); while (y.length < w) y.push(''); return y; });
      sh.getRange(r, 1, rows.length, w).setValues(rows).setNumberFormat('#,##0.00');
      sh.getRange(r, 1, 1, w).setFontWeight('bold').setBackground('#ece6f0');
      r += rows.length;
    }
    r++;
  });
  sh.setColumnWidth(1, 280);
  sh.setFrozenRows(0);
  var blank = ss.getSheetByName('Sheet1');
  if (blank && ss.getSheets().length > 1) ss.deleteSheet(blank);
  return { ok: true, url: ss.getUrl() };
}

// ================= PO ORDERS ("PO Orders" tab, nijei toiri hoy) =================
function poSheet_() {
  var ss = ss_();
  var sh = ss.getSheetByName('PO Orders');
  if (!sh) {
    sh = ss.insertSheet('PO Orders');
    sh.appendRow(['ID', 'PO No', 'Customer', 'Item', 'Ordered Qty', 'PO Date', 'Note']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function getPOs_() {
  var rows = poSheet_().getDataRange().getValues().slice(1).filter(function (r) { return r[0] !== ''; }).map(function (r) {
    return { id: String(r[0]), po: String(r[1]).trim(), cust: String(r[2]).trim(), item: String(r[3]).trim(), qty: numCell_(r, 4), date: dateIso_(r[5]), note: String(r[6]) };
  });
  return { ok: true, pos: rows };
}

function savePO_(d) {
  var id = String(d.id || ''), po = String(d.po || '').trim(), item = String(d.item || '').trim(), qty = Number(d.qty);
  if (!id || !po || !item || !(qty > 0)) return { ok: false, error: 'Enter PO No, item and ordered quantity' };
  var sh = poSheet_(), data = sh.getDataRange().getValues(), at = -1;
  data.forEach(function (r, i) { if (i > 0 && String(r[0]) === id) at = i + 1; });
  var row = at > 0 ? at : sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, 7).setNumberFormats([['@', '@', '@', '@', '#,##0.##', '@', '@']])
    .setValues([[id, po, String(d.cust || '').trim(), item, qty, String(d.date || ''), String(d.note || '')]]);
  return { ok: true };
}

// ================= TRASH (delete korle 48 ghonta "Trash" tab e thake, tarpor nije muchhe jay) =================
var TRASH_HOURS = 48;

function trashSheet_() {
  var ss = ss_();
  var sh = ss.getSheetByName('Trash');
  if (!sh) {
    sh = ss.insertSheet('Trash');
    sh.appendRow(['ID', 'Type', 'Item', 'Deleted At', 'Expires At', 'Data']);
    sh.setFrozenRows(1);
    sh.getRange('A:F').setNumberFormat('@');
  }
  return sh;
}

function trashPut_(type, label, payload) {
  var sh = trashSheet_(), now = new Date(), id = 'T' + now.getTime() + Math.floor(Math.random() * 1000);
  sh.appendRow([id, type, label, now.toISOString(), new Date(now.getTime() + TRASH_HOURS * 3600000).toISOString(), JSON.stringify(payload)]);
  return id;
}

// meyad shesh howa trash entry gulo chirotore muchhe dey
function purgeExpired_() {
  var sh = trashSheet_(), data = sh.getDataRange().getValues(), now = Date.now();
  for (var i = data.length - 1; i >= 1; i--) {
    if (Date.parse(String(data[i][4])) < now) sh.deleteRow(i + 1);
  }
}

// ekbar chalan: hourly auto-clean chalu hoye jabe (na chalale-o system kholle purono gulo muchhe jay)
function setupTrashTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'purgeExpired_') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('purgeExpired_').timeBased().everyHours(1).create();
}

function getTrash_() {
  purgeExpired_();
  var rows = trashSheet_().getDataRange().getValues().slice(1).filter(function (r) { return r[0] !== ''; }).map(function (r) {
    return { id: String(r[0]), type: String(r[1]), label: String(r[2]), deletedAt: String(r[3]), expiresAt: String(r[4]) };
  });
  rows.sort(function (a, b) { return b.deletedAt.localeCompare(a.deletedAt); });
  return { ok: true, trash: rows };
}

function labelFor_(type, v) {
  function s(i) { return String(v[i] === undefined ? '' : v[i]).trim(); }
  if (type === 'Vendor Payment') return s(2) + ' - ' + s(3) + ' (' + dateIso_(v[1]) + ')';
  if (type === 'Diary') return s(2) + ': ' + s(3) + ' - ' + s(5);
  if (type === 'Quotation') return s(2) + ' - ' + s(3) + ' (' + s(4) + ')';
  if (type === 'Accounts Entry') return s(2) + ' ' + (s(3) || s(4)) + ' - ' + s(6);
  if (type === 'Investor') return s(1) + ' (' + s(2) + '%)';
  if (type === 'PO Order') return 'PO ' + s(1) + ' - ' + s(3) + ' (' + s(4) + ')';
  if (type === 'Vendor Account') return s(1) + ' - ' + s(2) + ' ' + s(3);
  if (type === 'Bank Account') return s(1) + ' - ' + s(2);
  return type;
}

function captureRow_(sh, r) {
  var rg = sh.getRange(r, 1, 1, sh.getLastColumn());
  return {
    r: r,
    v: rg.getValues()[0].map(function (x) { return x instanceof Date ? { __d: x.getTime() } : x; }),
    f: rg.getFormulasR1C1()[0],
    fm: rg.getNumberFormats()[0]
  };
}

function restoreRow_(sh, rec) {
  var last = sh.getLastRow(), at = rec.r <= last ? rec.r : last + 1;
  if (at <= last) sh.insertRowBefore(at);
  var rg = sh.getRange(at, 1, 1, rec.v.length);
  rg.setNumberFormats([rec.fm]);
  rg.setValues([rec.v.map(function (x) { return x && x.__d !== undefined ? new Date(x.__d) : x; })]);
  rec.f.forEach(function (fx, i) { if (fx) sh.getRange(at, i + 1).setFormulaR1C1(fx); });
}

// row gulo age Trash e rakhe tarpor sheet theke muchhe (rowNums = 1-based row number)
function softDelete_(sh, rowNums, type, label) {
  rowNums = rowNums.slice().sort(function (a, b) { return a - b; });
  var recs = rowNums.map(function (r) { return captureRow_(sh, r); });
  trashPut_(type, label || labelFor_(type, recs[0].v), { sheet: sh.getName(), rows: recs });
  rowNums.slice().reverse().forEach(function (r) { sh.deleteRow(r); });
}

function trashAdd_(d) {
  if (!d.type || !d.label) return { ok: false, error: 'Missing trash data' };
  return { ok: true, id: trashPut_(String(d.type), String(d.label), d.payload) };
}

function findTrash_(id) {
  var sh = trashSheet_(), data = sh.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) return { sh: sh, row: i + 1, type: String(data[i][1]), payload: JSON.parse(String(data[i][5])) };
  }
  return null;
}

function billUsed_(billNo) {
  var d = billSheet_().getDataRange().getValues();
  for (var i = 1; i < d.length; i++) if (String(d[i][0]).trim() === String(billNo)) return true;
  return false;
}

function restoreTrash_(d) {
  var t = findTrash_(d.id);
  if (!t) return { ok: false, error: 'This item is no longer in Trash (it may have expired)' };
  if (t.type === 'Invoice') return { ok: true, type: 'Invoice', invoice: t.payload, used: billUsed_(t.payload.billNo) };
  var sh = ss_().getSheetByName(t.payload.sheet);
  if (!sh) return { ok: false, error: 'Sheet "' + t.payload.sheet + '" not found' };
  t.payload.rows.forEach(function (rec) { restoreRow_(sh, rec); });
  var nm = t.payload.sheet;
  if (nm === 'Diary Data' || nm === 'Vendor Payment') {
    t.payload.rows.forEach(function (rec) { var m = dateIso_(rec.v[1] && rec.v[1].__d !== undefined ? new Date(rec.v[1].__d) : rec.v[1]).slice(0, 7); buildMonth_(m); });
  }
  t.sh.deleteRow(t.row);
  return { ok: true, type: t.type };
}

// Invoice restore: Firebase e doc firiye dewar por Sheet er Bill tab + challan er Bill No bosay
function finishRestoreBill_(d) {
  var t = findTrash_(d.id);
  if (!t || t.type !== 'Invoice') return { ok: false, error: 'This item is no longer in Trash' };
  var p = t.payload, billNo = String(p.billNo);
  if (billUsed_(billNo)) return { ok: false, error: 'Bill No ' + billNo + ' is already used by another invoice' };
  var challans = (p.challans || []).map(function (x) { return String(x).trim(); });
  billSheet_().appendRow([billNo, p.date || '', p.name || '', p.address || '', p.po || '', challans.join(', '), p.total || 0, JSON.stringify(p.items || [])]);
  var r = syncChallans_(billNo, challans);
  if (r.error) return { ok: false, error: r.error };
  t.sh.deleteRow(t.row);
  return { ok: true, added: r.added };
}

function purgeTrash_(d) {
  var sh = trashSheet_();
  if (d.all) { if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1); return { ok: true }; }
  var t = findTrash_(d.id);
  if (t) t.sh.deleteRow(t.row);
  return { ok: true };
}

// ================= VENDOR BANK ACCOUNTS ("Vendor Accounts" tab, nijei toiri hoy) =================
function vaSheet_() {
  var ss = ss_();
  var sh = ss.getSheetByName('Vendor Accounts');
  if (!sh) {
    sh = ss.insertSheet('Vendor Accounts');
    sh.appendRow(['ID', 'Vendor', 'Bank', 'Account No', 'Note']);
    sh.setFrozenRows(1);
    sh.getRange('A:E').setNumberFormat('@');
  }
  return sh;
}

function getVAccs_() {
  var rows = vaSheet_().getDataRange().getValues().slice(1).filter(function (r) { return r[0] !== ''; }).map(function (r) {
    return { id: String(r[0]), vendor: String(r[1]).trim(), bank: String(r[2]).trim(), acc: String(r[3]).trim(), note: String(r[4]) };
  });
  return { ok: true, vaccs: rows };
}

function saveVAcc_(d) {
  var id = String(d.id || ''), v = String(d.vendor || '').trim(), b = String(d.bank || '').trim(), a = String(d.acc || '').trim();
  if (!id || !v || !b || !a) return { ok: false, error: 'Enter vendor, bank and account number' };
  var sh = vaSheet_(), data = sh.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === id) return { ok: true };
    if (String(data[i][1]).trim().toLowerCase() === v.toLowerCase() && String(data[i][2]).trim().toLowerCase() === b.toLowerCase() && String(data[i][3]).trim() === a) return { ok: false, error: 'This account is already saved for this vendor' };
  }
  sh.getRange(sh.getLastRow() + 1, 1, 1, 5).setNumberFormat('@').setValues([[id, v, b, a, String(d.note || '')]]);
  return { ok: true };
}

function updateVAcc_(d) {
  var id = String(d.id || ''), b = String(d.bank || '').trim(), a = String(d.acc || '').trim();
  if (!id || !b || !a) return { ok: false, error: 'Enter bank and account number' };
  var sh = vaSheet_(), data = sh.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === id) {
      sh.getRange(i + 1, 3, 1, 2).setNumberFormat('@').setValues([[b, a]]);
      return { ok: true };
    }
  }
  return { ok: false, error: 'Account not found (it may have been deleted)' };
}

function updateBankAcc_(d) {
  var id = String(d.id || ''), a = String(d.acc || '').trim();
  if (!id || !a) return { ok: false, error: 'Enter the account number' };
  var sh = baSheet_(), data = sh.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === id) {
      sh.getRange(i + 1, 3, 1, 1).setNumberFormat('@').setValues([[a]]);
      return { ok: true };
    }
  }
  return { ok: false, error: 'Account not found (it may have been deleted)' };
}

// ================= COMPANY BANK ACCOUNTS ("Bank Accounts" tab: kon bank er kon A/C number theke payment hoy) =================
function baSheet_() {
  var ss = ss_();
  var sh = ss.getSheetByName('Bank Accounts');
  if (!sh) {
    sh = ss.insertSheet('Bank Accounts');
    sh.appendRow(['ID', 'Bank', 'Account No']);
    sh.setFrozenRows(1);
    sh.getRange('A:C').setNumberFormat('@');
  }
  return sh;
}

function getBankAccs_() {
  var rows = baSheet_().getDataRange().getValues().slice(1).filter(function (r) { return r[0] !== ''; }).map(function (r) {
    return { id: String(r[0]), bank: String(r[1]).trim(), acc: String(r[2]).trim() };
  });
  return { ok: true, bankaccs: rows };
}

function saveBankAcc_(d) {
  var id = String(d.id || ''), b = String(d.bank || '').trim(), a = String(d.acc || '').trim();
  if (!id || !b || !a) return { ok: false, error: 'Enter the bank and account number' };
  var sh = baSheet_(), data = sh.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === id) return { ok: true };
    if (String(data[i][1]).trim().toLowerCase() === b.toLowerCase() && String(data[i][2]).trim() === a) return { ok: false, error: 'This account number is already saved for this bank' };
  }
  sh.getRange(sh.getLastRow() + 1, 1, 1, 3).setNumberFormat('@').setValues([[id, b, a]]);
  return { ok: true };
}

// ================= BILL REPORT: payment edit =================
function updateReceipt_(d) {
  var group = String(d.group || ''), items = d.items || [];
  if (!group || !d.date || !items.length) return { ok: false, error: 'Enter date and bill amounts' };
  var sh = receiptSheet_(), data = sh.getDataRange().getValues(), found = false;
  for (var i = data.length - 1; i >= 1; i--) {
    if (String(data[i][0]) === group) { sh.deleteRow(i + 1); found = true; }
  }
  if (!found) return { ok: false, error: 'This payment was not found (it may have been deleted)' };
  var rows = items.map(function (x) { return [group, String(d.date), String(x.bill), Number(x.amount) || 0, String(d.method || 'Cash')]; });
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, 5).setNumberFormats(rows.map(function () { return ['@', '@', '@', '#,##0.00', '@']; })).setValues(rows);
  return { ok: true };
}

function doGet(e) {
  if (!licenseOk_()) return out_(LICENSE_BLOCKED);
  var action = (e && e.parameter && e.parameter.action) || '';
  if (action === 'version') return out_({ ok: true, version: 8 });
  if (action === 'nextbill') return out_({ ok: true, billNo: nextBill_() });
  if (action === 'entries') return out_(getEntries_());
  if (action === 'lists') return out_(getLists_());
  if (action === 'payments') return out_(getPayments_());
  if (action === 'quotes') return out_(getQuotes_());
  if (action === 'vaccs') return out_(getVAccs_());
  if (action === 'bankaccs') return out_(getBankAccs_());
  if (action === 'trash') return out_(getTrash_());
  if (action === 'pos') return out_(getPOs_());
  if (action === 'accounts') return out_(getAccounts_());
  if (action === 'receipts') return out_(getReceipts_());
  if (action === 'banks') return out_(getBanks_());
  if (action === 'diary') return out_({ ok: true, diary: diaryRows_(), links: diaryLinks_() });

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
        reBill: re,
        po: c.cPo === -1 ? '' : String(r[c.cPo]).trim(),
        cust: c.cCust === -1 ? '' : String(r[c.cCust]).trim()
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
  if (n < 2) { Logger.log('No rows to sort'); return; }
  c.sh.getRange(c.hdr + 2, 1, n, c.sh.getLastColumn()).sort({ column: c.cDate + 1, ascending: true });
  Logger.log(n + ' challan rows sorted by date');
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
  Logger.log('Reset done. Next Bill Number: ' + nextBill_());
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
      rfl: strCell_(r, c.cRfl),
      po: strCell_(r, c.cPo),
      cust: strCell_(r, c.cCust)
    });
  });
  return { ok: true, rows: rows };
}

// ================= DROPDOWN LISTS (Item / Vendor / Area / RFL Purchaser) =================
// "Lists" tab e 4 ta column: Particulars | Vendor Name | Area Name | RFL Purchaser
var LIST_HEADERS_ = ['Particulars', 'Vendor Name', 'Area Name', 'RFL Purchaser', 'Customer Name'];
var LIST_KEYS_ = ['item', 'vendor', 'area', 'rfl', 'cust'];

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
  sh.getRange(1, 1, out.length, LIST_KEYS_.length).setValues(out);
  sh.setFrozenRows(1);
}

function getLists_() {
  var sh = ss_().getSheetByName(LISTS_SHEET);
  var lists = { item: [], vendor: [], area: [], rfl: [], cust: [] };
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
  // purono Lists tab e Customer Name column nai: ager challan e lekha customer gulo diye shuru kori
  if (sh.getLastColumn() < LIST_KEYS_.length) {
    var e2 = getEntries_();
    if (e2.ok) { lists.cust = uniqSorted_(e2.rows.map(function (x) { return x.cust; })); }
    if (lists.cust.length) { writeLists_(lists); }
  }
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
  if (miss.length !== 0) return { ok: false, error: 'Column not found in Sheet: ' + miss.join(', ') };
  ensureCol_(c, 'cPo', 'PO No');
  ensureCol_(c, 'cCust', 'Customer Name');

  var challan = String(d.challan || '').trim();
  var orig = String(d.origChallan || '').trim();
  if (challan === '') return { ok: false, error: 'Enter the challan number' };
  var qty = Number(d.qty), pAmt = Number(d.pAmt), sRate = Number(d.sRate);
  if (!(qty > 0)) return { ok: false, error: 'Enter the delivery quantity' };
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
  if (dup !== -1) return { ok: false, error: 'Challan ' + challan + ' already exists in Sheet (row ' + dup + ')' };

  var sh = c.sh;
  var row;
  var tmplRow = lastRow;
  if (isUpdate) {
    if (target === -1) return { ok: false, error: 'Purono challan ' + orig + ' not found in Sheet' };
    var tr = c.data[target - 1];
    var billed = (strCell_(tr, c.cBill) !== '') || (strCell_(tr, c.cRe) !== '');
    if (billed) { if (challan !== orig) return { ok: false, error: 'This challan is billed, so its number cannot be changed' }; }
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
  put(c.cPo, String(d.po || '').trim(), false);
  put(c.cCust, String(d.cust || '').trim(), false);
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
  if (rowsFound.length === 0) return { ok: false, error: 'Challan ' + challan + ' not found in Sheet' };
  var blocked = rowsFound.filter(function (x) { return x.billed; });
  if (blocked.length !== 0) {
    return { ok: false, error: 'Challan ' + challan + ' is already billed (Bill ' + blocked[0].bill + '). Remove the challan from the invoice first, then delete.' };
  }
  var rws = rowsFound.map(function (x) { return x.row; }), first = c.data[rws[0] - 1];
  softDelete_(c.sh, rws, 'Challan', 'Challan #' + challan + ' - ' + strCell_(first, c.cPart) + ' (' + strCell_(first, c.cQty) + ')');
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
    if (d.mode === 'addPayment') { return out_(addPayment_(d)); }              // vendor payment
    if (d.mode === 'deletePayment') { return out_(deletePayment_(d)); }
    if (d.mode === 'saveQuote') { return out_(saveQuote_(d, false)); }         // pad / quotation save
    if (d.mode === 'deleteQuote') { return out_(saveQuote_(d, true)); }
    if (d.mode === 'saveDiary') { return out_(saveDiary_(d, false)); }
    if (d.mode === 'deleteDiary') { return out_(saveDiary_(d, true)); }
    if (d.mode === 'saveBanks') { return out_(saveBanks_(d)); }
    if (d.mode === 'saveReceipt') { return out_(saveReceipt_(d)); }
    if (d.mode === 'deleteReceipt') { return out_(deleteReceipt_(d)); }
    if (d.mode === 'saveAcc') { return out_(saveAcc_(d)); }
    if (d.mode === 'updateAcc') { return out_(updateAcc_(d)); }
    if (d.mode === 'deleteAcc') { return out_(deleteRowById_(accSheet_(), d.id)); }
    if (d.mode === 'saveInvestor') { return out_(saveInvestor_(d)); }
    if (d.mode === 'deleteInvestor') { return out_(deleteRowById_(invSheet_(), d.id)); }
    if (d.mode === 'saveReport') { return out_(saveReport_(d)); }
    if (d.mode === 'savePO') { return out_(savePO_(d)); }
    if (d.mode === 'deletePO') { return out_(deleteRowById_(poSheet_(), d.id)); }
    if (d.mode === 'trashAdd') { return out_(trashAdd_(d)); }
    if (d.mode === 'restoreTrash') { return out_(restoreTrash_(d)); }
    if (d.mode === 'finishRestoreBill') { return out_(finishRestoreBill_(d)); }
    if (d.mode === 'purgeTrash') { return out_(purgeTrash_(d)); }
    if (d.mode === 'saveVAcc') { return out_(saveVAcc_(d)); }
    if (d.mode === 'updateVAcc') { return out_(updateVAcc_(d)); }
    if (d.mode === 'updateBankAcc') { return out_(updateBankAcc_(d)); }
    if (d.mode === 'saveBankAcc') { return out_(saveBankAcc_(d)); }
    if (d.mode === 'deleteBankAcc') { return out_(deleteRowById_(baSheet_(), d.id)); }
    if (d.mode === 'deleteVAcc') { return out_(deleteRowById_(vaSheet_(), d.id)); }
    if (d.mode === 'updateReceipt') { return out_(updateReceipt_(d)); }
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

/*****************************************************************
 * THAI FOOD JOURNAL — Staff Backend (Google Apps Script)
 * -------------------------------------------------------------
 * Data store : a Google Sheet in YOUR Drive (auto-created).
 * Photos     : My Drive > Finance > 2. RECEIPT > [mmmYY]  (e.g. dec26)
 * Security   : salted SHA-256 passwords; signed login tokens;
 *              branch (AEON / Emart) is taken from the verified
 *              staff record on EVERY call, never from the phone.
 * Cost       : zero Claude API credits. Runs free on Google.
 *
 * FIRST-TIME SETUP (do this once):
 *   1. Run the function  setup  (pick it from the dropdown, click Run).
 *   2. Approve the permissions Google asks for (Sheets + Drive).
 *   3. Open  View > Logs  — copy the ADMIN_KEY and the test logins.
 *   4. Deploy > New deployment > Web app
 *        Execute as:  Me
 *        Who has access:  Anyone
 *      Copy the Web app URL and send it back to Claude.
 *****************************************************************/

var VERSION       = '1.2.0';
var TZ            = 'Asia/Kuching';
var BRANCHES      = ['AEON', 'Emart'];
var TOKEN_TTL_HOURS = 12;

var STAFF_HEADERS    = ['username','full_name','salt','pass_hash','branch','status','created_at','updated_at'];
var BRANCH_HEADERS   = ['name','active'];
var CASHBILL_HEADERS = ['id','created_at','bill_date','branch','username','doc_type','company','receipt_no','paid_by','payment_method','amount','items_json','drive_file_id','drive_url','photo_name'];
var DOC_TYPES  = ['Handwritten cash bill','Invoice','Cash bill receipt'];
var PAID_BYS   = ['TILL','Petty cash','Transfer'];
var CLOSING_HEADERS  = ['id','created_at','business_date','branch','username','opening_float','cash_sales','qr_sales','card_sales','petty_cash','cash_counted','expected_cash','variance','status','note'];

/* ===================== config / secrets ===================== */
function props(){ return PropertiesService.getScriptProperties(); }

function signingKey(){
  var k = props().getProperty('SIGNING_KEY');
  if (!k){ k = Utilities.getUuid() + Utilities.getUuid(); props().setProperty('SIGNING_KEY', k); }
  return k;
}
function adminKey(){
  var k = props().getProperty('ADMIN_KEY');
  if (!k){ k = 'TFJ-' + Utilities.getUuid(); props().setProperty('ADMIN_KEY', k); }
  return k;
}

/* ===================== spreadsheet access ===================== */
function ss(){
  var id = props().getProperty('SHEET_ID');
  if (id){ try { return SpreadsheetApp.openById(id); } catch(e){} }
  var s = SpreadsheetApp.create('Thai Food Journal — Staff Data');
  props().setProperty('SHEET_ID', s.getId());
  return s;
}
function sheet(name, headers){
  var s = ss().getSheetByName(name);
  if (!s){ s = ss().insertSheet(name); }
  if (headers && s.getLastRow() === 0){ s.appendRow(headers); }
  return s;
}
// Add any missing columns to an existing sheet's header row (safe schema evolution).
function ensureHeaders(name, headers){
  var s = sheet(name, headers);
  if (s.getLastRow() === 0){ s.appendRow(headers); return s; }
  var cur = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0];
  var add = headers.filter(function(h){ return cur.indexOf(h) < 0; });
  if (add.length){ s.getRange(1, cur.length + 1, 1, add.length).setValues([add]); }
  return s;
}
// Append a row from an object, matching the sheet's current header order.
function appendObj(name, headers, obj){
  var s = ensureHeaders(name, headers);
  var cur = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0];
  s.appendRow(cur.map(function(h){ return obj.hasOwnProperty(h) ? obj[h] : ''; }));
}
function readAll(name){
  var s = sheet(name);
  var data = s.getDataRange().getValues();
  if (data.length < 2) return [];
  var head = data[0], out = [];
  for (var r=1; r<data.length; r++){ out.push(rowToObj(head, data[r])); }
  return out;
}
function rowToObj(head,row){
  var o={};
  for (var i=0;i<head.length;i++){
    var v = row[i];
    if (v instanceof Date){
      // Sheets auto-converts date-looking text to Date cells; format back in Kuching
      var s = Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm:ss');
      v = (s.slice(11) === '00:00:00') ? s.slice(0,10) : s;
    }
    o[head[i]] = v;
  }
  return o;
}

/* ===================== small helpers ===================== */
function fmt(d){ return Utilities.formatDate(d, TZ, 'yyyy-MM-dd HH:mm:ss'); }
function sanitizeUser(u){ return String(u||'').toLowerCase().replace(/[^a-z0-9._-]/g,''); }
function randPw(){ return Math.random().toString(36).slice(2,8); }
function num(x){ var n = Number(x); return isNaN(n) ? 0 : n; }

function sha256(str){
  var raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, str, Utilities.Charset.UTF_8);
  return raw.map(function(b){ return ('0'+(b & 0xff).toString(16)).slice(-2); }).join('');
}
function hashPassword(pw, salt){ return sha256(salt + '|' + pw); }

/* ===================== login tokens ===================== */
function makeToken(username, branch){
  var exp = Date.now() + TOKEN_TTL_HOURS*3600*1000;
  var payload = username + '|' + branch + '|' + exp;
  var sig = sha256(signingKey() + '|' + payload);
  return Utilities.base64EncodeWebSafe(payload + '|' + sig);
}
function parseToken(token){
  try {
    var dec = Utilities.newBlob(Utilities.base64DecodeWebSafe(token)).getDataAsString();
    var p = dec.split('|');
    if (p.length !== 4) return null;
    var payload = p[0] + '|' + p[1] + '|' + p[2];
    if (sha256(signingKey() + '|' + payload) !== p[3]) return null;
    if (Date.now() > Number(p[2])) return null;
    return { username: p[0], branch: p[1] };
  } catch(e){ return null; }
}

/* ===================== staff lookup / auth ===================== */
function findStaff(username){
  var u = sanitizeUser(username);
  var data = sheet('Staff', STAFF_HEADERS).getDataRange().getValues();
  var head = data[0], idx = head.indexOf('username');
  for (var r=1; r<data.length; r++){
    if (sanitizeUser(data[r][idx]) === u) return { row: r+1, rec: rowToObj(head, data[r]) };
  }
  return null;
}
function scrubStaff(s){ var o={}; for (var k in s){ if (k!=='salt' && k!=='pass_hash') o[k]=s[k]; } return o; }

/* Returns {username, branch} using the CURRENT staff record (so a
   re-assign or an account disable takes effect immediately). */
function authStaff(b){
  var t = parseToken(b.token);
  if (!t) return null;
  var st = findStaff(t.username);
  if (!st) return null;
  if (String(st.rec.status).toLowerCase() !== 'active') return null;
  return { username: st.rec.username, branch: st.rec.branch };
}
function requireAdmin(b){ return !!b.adminKey && b.adminKey === adminKey(); }

function setCell(row, colName, value){
  var s = sheet('Staff');
  var head = s.getDataRange().getValues()[0];
  var col = head.indexOf(colName);
  if (col >= 0) s.getRange(row, col+1).setValue(value);
}
function touch(row){ setCell(row, 'updated_at', fmt(new Date())); }

/* ===================== web entry points ===================== */
// Opening the Web App URL in a browser serves the staff mobile app.
// (All data calls use doPost below, so the API still works.)
function doGet(e){
  var t = HtmlService.createTemplateFromFile('app');
  t.EXEC_URL = ScriptApp.getService().getUrl();
  return t.evaluate()
    .setTitle('Thai Food Journal — Staff')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e){
  var out;
  try {
    var body = (e && e.postData && e.postData.contents) ? JSON.parse(e.postData.contents) : {};
    out = route(body);
  } catch(err){ out = { ok:false, error:String(err) }; }
  return json(out);
}
function json(obj){
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function route(b){
  switch (b.action){
    case 'ping':             return { ok:true, version:VERSION };
    case 'login':            return actLogin(b);
    case 'submitCashbill':   return actSubmitCashbill(b);
    case 'submitClosing':    return actSubmitClosing(b);
    case 'listCashbills':    return actListCashbills(b);
    case 'listClosings':     return actListClosings(b);
    /* dashboard / admin (requires ADMIN_KEY) */
    case 'adminListStaff':   return actAdminListStaff(b);
    case 'adminCreateStaff': return actAdminCreateStaff(b);
    case 'adminUpdateStaff': return actAdminUpdateStaff(b);
    case 'adminResetPassword': return actAdminResetPassword(b);
    case 'adminSetStatus':   return actAdminSetStatus(b);
    case 'adminReassign':    return actAdminReassign(b);
    case 'adminSync':        return actAdminSync(b);
    default:                 return { ok:false, error:'UNKNOWN_ACTION' };
  }
}

/* ===================== staff actions ===================== */
function actLogin(b){
  var st = findStaff(b.username);
  if (!st) return { ok:false, error:'INVALID' };
  var rec = st.rec;
  if (String(rec.status).toLowerCase() !== 'active') return { ok:false, error:'INACTIVE' };
  if (hashPassword(String(b.password||''), rec.salt) !== rec.pass_hash) return { ok:false, error:'INVALID' };
  return {
    ok:true,
    token: makeToken(rec.username, rec.branch),
    staff: { username: rec.username, fullName: rec.full_name, branch: rec.branch }
  };
}

function parseDate(s, fallback){
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s||''));
  if (!m) return fallback;
  return new Date(Number(m[1]), Number(m[2])-1, Number(m[3]), 12, 0, 0);
}

function actSubmitCashbill(b){
  var au = authStaff(b); if (!au) return { ok:false, error:'AUTH' };
  var now = new Date();
  var billWhen = parseDate(b.billDate, now);                 // bill date (can be backdated)
  var billDateStr = Utilities.formatDate(billWhen, TZ, 'yyyy-MM-dd');
  var receiptNo = String(b.receiptNo||'').trim();
  if (!receiptNo) return { ok:false, error:'RECEIPT_REQUIRED' };
  if (!b.photoBase64) return { ok:false, error:'PHOTO_REQUIRED' };

  var docType = String(b.docType||'').trim();
  var company = String(b.company||'').trim();
  var paidBy  = String(b.paidBy||'').trim();

  // Line items: [{desc, unit, qty}] -> total = sum(unit*qty). Fall back to b.amount if no items.
  var items = Array.isArray(b.items) ? b.items.map(function(it){
    var unit = num(it.unit), qty = num(it.qty) || 1;
    return { desc: String(it.desc||'').trim(), unit: unit, qty: qty, total: +(unit*qty).toFixed(2) };
  }).filter(function(it){ return it.desc || it.total; }) : [];
  var amount = items.length ? +items.reduce(function(s,it){ return s + it.total; }, 0).toFixed(2) : num(b.amount);
  if (amount < 0) return { ok:false, error:'AMOUNT_INVALID' };

  var up = savePhoto(au.branch, au.username, receiptNo, amount, paidBy || docType, b.photoBase64, billWhen);
  var id = Utilities.getUuid();
  appendObj('Cashbills', CASHBILL_HEADERS, {
    id:id, created_at:fmt(now), bill_date:billDateStr, branch:au.branch, username:au.username,
    doc_type:docType, company:company, receipt_no:receiptNo,
    paid_by:paidBy, payment_method:paidBy, amount:amount,
    items_json: JSON.stringify(items),
    drive_file_id:up.fileId, drive_url:up.url, photo_name:up.name
  });
  return { ok:true, id:id, amount:amount, driveUrl:up.url, driveFileId:up.fileId, photoName:up.name };
}

function actSubmitClosing(b){
  var au = authStaff(b); if (!au) return { ok:false, error:'AUTH' };
  var now = new Date();
  var bd  = b.businessDate || Utilities.formatDate(now, TZ, 'yyyy-MM-dd');
  var openingFloat = num(b.openingFloat), cash = num(b.cashSales), qr = num(b.qrSales),
      card = num(b.cardSales), petty = num(b.pettyCash), counted = num(b.cashCounted);

  // Cash drawer reconciliation (QR/card do not hit the drawer):
  var expected = +(openingFloat + cash - petty).toFixed(2);
  var variance = +(counted - expected).toFixed(2);
  var status   = Math.abs(variance) < 0.01 ? 'TALLIED' : (variance < 0 ? 'SHORT' : 'EXTRA');

  // Staff cannot post a non-tallied drawer silently — they must acknowledge.
  if (status !== 'TALLIED' && b.acknowledged !== true){
    return { ok:false, error:'NEEDS_ACK', expected:expected, variance:variance, status:status };
  }
  var id = Utilities.getUuid();
  sheet('Closings', CLOSING_HEADERS).appendRow([
    id, fmt(now), bd, au.branch, au.username,
    openingFloat, cash, qr, card, petty, counted, expected, variance, status, String(b.note||'')
  ]);
  return { ok:true, id:id, expected:expected, variance:variance, status:status };
}

function actListCashbills(b){
  var au = authStaff(b); if (!au) return { ok:false, error:'AUTH' };
  var rows = readAll('Cashbills').filter(function(x){ return x.branch === au.branch; });
  if (b.date) rows = rows.filter(function(x){ return String(x.created_at).slice(0,10) === b.date; });
  rows.sort(function(a,c){ return String(c.created_at).localeCompare(String(a.created_at)); });
  return { ok:true, rows: rows };
}
function actListClosings(b){
  var au = authStaff(b); if (!au) return { ok:false, error:'AUTH' };
  var rows = readAll('Closings').filter(function(x){ return x.branch === au.branch; });
  if (b.date) rows = rows.filter(function(x){ return String(x.business_date) === b.date; });
  rows.sort(function(a,c){ return String(c.created_at).localeCompare(String(a.created_at)); });
  return { ok:true, rows: rows };
}

/* ===================== admin / dashboard actions ===================== */
function actAdminListStaff(b){
  if (!requireAdmin(b)) return { ok:false, error:'ADMIN' };
  return { ok:true, staff: readAll('Staff').map(scrubStaff), branches: BRANCHES };
}
function actAdminCreateStaff(b){
  if (!requireAdmin(b)) return { ok:false, error:'ADMIN' };
  var username = sanitizeUser(b.username);
  if (!username) return { ok:false, error:'USERNAME_INVALID' };
  if (BRANCHES.indexOf(b.branch) < 0) return { ok:false, error:'BRANCH_INVALID' };
  if (findStaff(username)) return { ok:false, error:'EXISTS' };
  var salt = Utilities.getUuid(), now = fmt(new Date());
  sheet('Staff', STAFF_HEADERS).appendRow([
    username, String(b.fullName||username), salt, hashPassword(String(b.password||''), salt),
    b.branch, 'active', now, now
  ]);
  return { ok:true, username: username };
}
function actAdminUpdateStaff(b){
  if (!requireAdmin(b)) return { ok:false, error:'ADMIN' };
  var st = findStaff(b.username); if (!st) return { ok:false, error:'NOT_FOUND' };
  if (b.fullName !== undefined) setCell(st.row, 'full_name', String(b.fullName));
  touch(st.row); return { ok:true };
}
function actAdminResetPassword(b){
  if (!requireAdmin(b)) return { ok:false, error:'ADMIN' };
  var st = findStaff(b.username); if (!st) return { ok:false, error:'NOT_FOUND' };
  var salt = Utilities.getUuid();
  setCell(st.row, 'salt', salt);
  setCell(st.row, 'pass_hash', hashPassword(String(b.password||''), salt));
  touch(st.row); return { ok:true };
}
function actAdminSetStatus(b){
  if (!requireAdmin(b)) return { ok:false, error:'ADMIN' };
  var st = findStaff(b.username); if (!st) return { ok:false, error:'NOT_FOUND' };
  setCell(st.row, 'status', b.status === 'inactive' ? 'inactive' : 'active');
  touch(st.row); return { ok:true };
}
function actAdminReassign(b){
  if (!requireAdmin(b)) return { ok:false, error:'ADMIN' };
  if (BRANCHES.indexOf(b.branch) < 0) return { ok:false, error:'BRANCH_INVALID' };
  var st = findStaff(b.username); if (!st) return { ok:false, error:'NOT_FOUND' };
  setCell(st.row, 'branch', b.branch); touch(st.row); return { ok:true };
}
function actAdminSync(b){
  if (!requireAdmin(b)) return { ok:false, error:'ADMIN' };
  return {
    ok:true,
    branches:  BRANCHES,
    staff:     readAll('Staff').map(scrubStaff),
    cashbills: readAll('Cashbills'),
    closings:  readAll('Closings')
  };
}

/* ===================== Drive photo storage ===================== */
function getOrCreateChild(parent, name){
  var it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}
function receiptRoot(){
  var finance = getOrCreateChild(DriveApp.getRootFolder(), 'Finance');
  return getOrCreateChild(finance, '2. RECEIPT');
}
function monthFolderName(d){
  return Utilities.formatDate(d, TZ, 'MMM').toLowerCase() + Utilities.formatDate(d, TZ, 'yy'); // nov26
}
function savePhoto(branch, username, receiptNo, amount, payment, b64, when){
  var folder = getOrCreateChild(receiptRoot(), monthFolderName(when));
  var clean  = b64.indexOf(',') >= 0 ? b64.split(',')[1] : b64;
  var bytes  = Utilities.base64Decode(clean);
  var safe   = function(x){ return String(x).replace(/[^A-Za-z0-9._-]/g,''); };
  var dateStr = Utilities.formatDate(when, TZ, 'yyyyMMdd');
  var amtStr  = 'MYR' + num(amount).toFixed(2);
  var name = [safe(branch), dateStr, safe(receiptNo), safe(amtStr), safe(username)].join('_') + '.jpg';
  var file = folder.createFile(Utilities.newBlob(bytes, 'image/jpeg', name));
  file.setDescription('Branch: ' + branch + ' | Staff: ' + username +
                      ' | Receipt: ' + receiptNo + ' | Payment: ' + payment +
                      ' | Amount: MYR ' + num(amount).toFixed(2));
  return { fileId: file.getId(), url: file.getUrl(), name: name };
}

/* ===================== one-time setup ===================== */
function setup(){
  var s = ss();
  sheet('Staff',     STAFF_HEADERS);
  sheet('Branches',  BRANCH_HEADERS);
  sheet('Cashbills', CASHBILL_HEADERS);
  sheet('Closings',  CLOSING_HEADERS);

  var br = sheet('Branches');
  if (br.getLastRow() === 1){ BRANCHES.forEach(function(x){ br.appendRow([x, 'active']); }); }

  receiptRoot();        // make sure Finance > 2. RECEIPT exists
  signingKey();
  var ak = adminKey();

  var seeded = [];
  if (readAll('Staff').length === 0){
    [ {u:'admin',  f:'Administrator', br:'AEON',  pw:randPw()},
      {u:'aeon1',  f:'AEON Staff 1',  br:'AEON',  pw:randPw()},
      {u:'emart1', f:'Emart Staff 1', br:'Emart', pw:randPw()} ]
    .forEach(function(x){
      var salt = Utilities.getUuid(), now = fmt(new Date());
      sheet('Staff').appendRow([x.u, x.f, salt, hashPassword(x.pw, salt), x.br, 'active', now, now]);
      seeded.push(x.u + '  /  ' + x.pw + '   (' + x.br + ')');
    });
  }

  Logger.log('================ THAI FOOD JOURNAL backend ready ================');
  Logger.log('Data spreadsheet : ' + s.getUrl());
  Logger.log('ADMIN_KEY (keep secret, give to Claude for the dashboard):');
  Logger.log('   ' + ak);
  Logger.log('Test logins (username / password / branch):');
  seeded.forEach(function(l){ Logger.log('   ' + l); });
  Logger.log('----------------------------------------------------------------');
  Logger.log('NEXT: Deploy > New deployment > Web app');
  Logger.log('      Execute as = Me ,  Who has access = Anyone');
  Logger.log('      Copy the Web app URL and send it to Claude.');
  Logger.log('================================================================');
}

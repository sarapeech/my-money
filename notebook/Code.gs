/**
 * สมุดงานของฉัน — ฐานข้อมูลบน Google Sheet (Google Apps Script)
 *
 * วิธีใช้: สร้าง Google Sheet ใหม่ → เมนู ส่วนขยาย (Extensions) → Apps Script
 * วางโค้ดทั้งหมดนี้ → แก้ TOKEN ด้านล่าง → Deploy เป็น Web app
 * (Execute as: Me / Who has access: Anyone) แล้วนำ URL ไปใส่ในหน้า "ตั้งค่า" ของแอป
 */

// ★ ตั้งรหัสผ่านของคุณเอง (ยาว ๆ เดายาก) แล้วกรอกค่าเดียวกันในแอป
const TOKEN = 'เปลี่ยนเป็นรหัสของคุณเอง';

// หัวคอลัมน์ของแต่ละชีต (ต้องตรงกับแอป — ห้ามเปลี่ยนชื่อ/ลำดับ)
const SCHEMA = {
  money:  ['id','date','type','category','note','amount','budget','files','updatedAt'],
  work:   ['id','date','time','title','kind','round','status','note','files','updatedAt'],
  diary:  ['id','date','text','files','updatedAt'],
  rubber: ['id','date','status','kind','weight','receipt','price','drc','amount','saleDate','share','paid','note','files','updatedAt'],
  tasks:  ['id','date','time','title','kind','lead','repeat','done','note','files','updatedAt']
};
const TEXT_COLS = ['id','date','time','round','receipt','saleDate','updatedAt']; // เก็บเป็นข้อความ กัน Sheets แปลงวันที่เอง
const NUM_COLS = { money:['amount','budget'], rubber:['weight','price','drc','amount','share','paid'], tasks:['lead','done'] };

// ---------------------------------------------------------------- Web app
function doGet(e)  { return handle_(e && e.parameter ? e.parameter : {}); }
function doPost(e) {
  var body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) {}
  return handle_(body);
}

function handle_(p) {
  if (p.token !== TOKEN) return out_({ ok: false, error: 'รหัสผ่านไม่ถูกต้อง' });
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    ensure_();
    var op = p.op || p.action;
    if (op === 'ping') return out_({ ok: true });
    if (op === 'all')  return out_({ ok: true, data: readAll_() });
    if (op === 'upsert')  { upsert_(p.sheet, p.rows || []); return out_({ ok: true }); }
    if (op === 'delete')  { remove_(p.sheet, p.id);         return out_({ ok: true }); }
    if (op === 'setting') { setSetting_(p.key, p.value);    return out_({ ok: true }); }
    if (op === 'upload')  { return out_({ ok: true, file: upload_(p) }); }
    if (op === 'trash')   { trashFile_(p.id);               return out_({ ok: true }); }
    return out_({ ok: false, error: 'ไม่รู้จักคำสั่ง: ' + op });
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// ---------------------------------------------------------------- ชีต
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function ensure_() {
  var ss = ss_();
  Object.keys(SCHEMA).forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
      var h = SCHEMA[name];
      sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#E7F6EE');
      sh.setFrozenRows(1);
      h.forEach(function (c, i) { if (TEXT_COLS.indexOf(c) >= 0) sh.getRange(1, i + 1, sh.getMaxRows(), 1).setNumberFormat('@'); });
    } else {
      migrate_(sh, name);
    }
  });
  var st = ss.getSheetByName('settings');
  if (!st) {
    st = ss.insertSheet('settings');
    st.getRange(1, 1, 1, 2).setValues([['key', 'value']]).setFontWeight('bold').setBackground('#E7F6EE');
    st.getRange(1, 1, st.getMaxRows(), 2).setNumberFormat('@');
    st.setFrozenRows(1);
  }
  var first = ss.getSheetByName('Sheet1') || ss.getSheetByName('ชีต1');
  if (first && ss.getSheets().length > 1 && first.getLastRow() === 0) ss.deleteSheet(first);
}

// ถ้าโครงคอลัมน์ของชีตเก่าไม่ตรงกับเวอร์ชันใหม่ ให้จัดคอลัมน์ใหม่ตามชื่อหัวคอลัมน์ (ข้อมูลเดิมไม่หาย)
function migrate_(sh, name) {
  var want = SCHEMA[name], lastCol = sh.getLastColumn();
  if (lastCol < 1) return;
  var have = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
  if (have.join('|') === want.join('|')) return;
  var n = sh.getLastRow() - 1, old = n > 0 ? sh.getRange(2, 1, n, lastCol).getValues() : [];
  var rows = old.map(function (r) { return want.map(function (c) { var i = have.indexOf(c); return i >= 0 ? r[i] : ''; }); });
  sh.clearContents();
  sh.getRange(1, 1, 1, want.length).setValues([want]).setFontWeight('bold').setBackground('#E7F6EE');
  want.forEach(function (c, i) { if (TEXT_COLS.indexOf(c) >= 0) sh.getRange(1, i + 1, sh.getMaxRows(), 1).setNumberFormat('@'); });
  if (rows.length) sh.getRange(2, 1, rows.length, want.length).setValues(rows);
}

function cell_(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return v;
}

function readAll_() {
  var data = {};
  Object.keys(SCHEMA).forEach(function (name) {
    var sh = ss_().getSheetByName(name), h = SCHEMA[name], n = sh.getLastRow() - 1, rows = [];
    if (n > 0) {
      sh.getRange(2, 1, n, h.length).getValues().forEach(function (r) {
        if (!r[0]) return;
        var o = {};
        h.forEach(function (c, i) { o[c] = cell_(r[i]); });
        // เวลา (HH:mm) ที่ Sheets อาจแปลงเป็น Date
        if (r[h.indexOf('time')] instanceof Date) o.time = Utilities.formatDate(r[h.indexOf('time')], Session.getScriptTimeZone(), 'HH:mm');
        rows.push(o);
      });
    }
    data[name] = rows;
  });
  var st = ss_().getSheetByName('settings'), s = {}, m = st.getLastRow() - 1;
  if (m > 0) st.getRange(2, 1, m, 2).getValues().forEach(function (r) { if (r[0]) s[r[0]] = String(r[1]); });
  data.settings = s;
  return data;
}

function upsert_(name, rows) {
  if (!SCHEMA[name]) throw new Error('ไม่มีชีต ' + name);
  if (!rows.length) return;
  var sh = ss_().getSheetByName(name), h = SCHEMA[name], n = sh.getLastRow() - 1;
  var cur = n > 0 ? sh.getRange(2, 1, n, h.length).getValues() : [];
  var idx = {};
  cur.forEach(function (r, i) { idx[String(r[0])] = i; });
  rows.forEach(function (o) {
    var arr = h.map(function (c) { var v = o[c]; return v === undefined || v === null ? '' : v; });
    var key = String(o.id);
    if (idx.hasOwnProperty(key)) cur[idx[key]] = arr; else { idx[key] = cur.length; cur.push(arr); }
  });
  sh.getRange(2, 1, cur.length, h.length).setValues(cur);
}

function remove_(name, id) {
  if (!SCHEMA[name]) throw new Error('ไม่มีชีต ' + name);
  var sh = ss_().getSheetByName(name), n = sh.getLastRow() - 1;
  if (n < 1) return;
  var ids = sh.getRange(2, 1, n, 1).getValues();
  for (var i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0]) === String(id)) { sh.deleteRow(i + 2); return; }
  }
}

function setSetting_(key, value) {
  var st = ss_().getSheetByName('settings'), n = st.getLastRow() - 1;
  if (n > 0) {
    var ks = st.getRange(2, 1, n, 1).getValues();
    for (var i = 0; i < ks.length; i++) {
      if (String(ks[i][0]) === String(key)) { st.getRange(i + 2, 2).setValue(value); return; }
    }
  }
  st.appendRow([key, value]);
}

// ---------------------------------------------------------------- ไฟล์แนบ (Google Drive)
// เก็บในโฟลเดอร์ "สมุดงานของฉัน-ไฟล์แนบ" ใน Drive ของเจ้าของสคริปต์ (ส่วนตัว ไม่แชร์ใคร)
function folder_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var it = DriveApp.getFoldersByName('สมุดงานของฉัน-ไฟล์แนบ');
  var f = it.hasNext() ? it.next() : DriveApp.createFolder('สมุดงานของฉัน-ไฟล์แนบ');
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}
function upload_(p) {
  if (!p.data) throw new Error('ไม่มีข้อมูลไฟล์');
  var blob = Utilities.newBlob(Utilities.base64Decode(p.data), p.mime || 'application/octet-stream', p.name || 'file');
  var f = folder_().createFile(blob);
  return { id: f.getId(), url: f.getUrl(), name: f.getName() };
}
function trashFile_(id) {
  try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {}
}

// ---------------------------------------------------------------- แจ้งเตือนทางอีเมล / LINE (ไม่บังคับ)
/**
 * ส่งสรุปงานเลยกำหนด / วันนี้ / พรุ่งนี้ เข้าอีเมลเจ้าของสคริปต์
 * รัน installTrigger() หนึ่งครั้งเพื่อให้ส่งอัตโนมัติทุกเช้า ~07:00
 * ส่ง LINE เพิ่ม (ไม่บังคับ): Project Settings → Script properties เพิ่ม LINE_TOKEN (Channel access token ของ LINE OA)
 * และ LINE_TO (userId ผู้รับ)
 */
function sendDailyDigest() {
  ensure_();
  var tz = Session.getScriptTimeZone();
  var today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var tmr = Utilities.formatDate(new Date(Date.now() + 864e5), tz, 'yyyy-MM-dd');
  var tasks = readAll_().tasks.filter(function (t) { return !Number(t.done) && t.date; });
  var od = tasks.filter(function (t) { return t.date < today; });
  var td = tasks.filter(function (t) { return t.date === today; });
  var tm = tasks.filter(function (t) { return t.date === tmr; });
  if (!od.length && !td.length && !tm.length) return;
  function fmt(list) { return list.map(function (t) { return '• ' + (t.time ? t.time + ' ' : '') + t.title + (t.date < today ? ' (' + t.date + ')' : ''); }).join('\n'); }
  var parts = [];
  if (od.length) parts.push('⚠️ เลยกำหนด\n' + fmt(od));
  if (td.length) parts.push('📍 วันนี้\n' + fmt(td));
  if (tm.length) parts.push('📅 พรุ่งนี้\n' + fmt(tm));
  var body = parts.join('\n\n');
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'สมุดงาน: สรุปงานวันนี้ ' + today, body);
  var props = PropertiesService.getScriptProperties();
  var lt = props.getProperty('LINE_TOKEN'), to = props.getProperty('LINE_TO');
  if (lt && to) {
    UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
      method: 'post', contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + lt },
      payload: JSON.stringify({ to: to, messages: [{ type: 'text', text: 'สมุดงาน\n\n' + body }] }),
      muteHttpExceptions: true
    });
  }
}

function installTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'sendDailyDigest') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('sendDailyDigest').timeBased().everyDays(1).atHour(7).create();
}

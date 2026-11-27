/**
 * ระบบหลังบ้านรับงาน — Google Apps Script + Google Sheet
 *
 * วิธีติดตั้ง
 * 1) สร้าง Google Sheet เปล่า > Extensions > Apps Script > วางโค้ดนี้แทนของเดิม > Save
 * 2) เลือกฟังก์ชัน setup ที่แถบด้านบน แล้วกด Run หนึ่งครั้ง (อนุญาตสิทธิ์ Sheet/Drive) จะได้แท็บข้อมูลครบทุกตาราง
 * 3) Project Settings > Script properties > Add: ADMIN_PASS = รหัสแอดมินที่ต้องการ (ถ้าไม่ตั้ง จะเป็น 1234)
 * 4) Deploy > New deployment > Web app > Execute as: Me, Who has access: Anyone > Deploy
 * 5) คัดลอก Web app URL ไปใส่ API_URL ใน index.html
 * หมายเหตุ: ทุกครั้งที่แก้โค้ดนี้ ต้อง Deploy > Manage deployments > Edit > New version
 */
var TABLES = {
  customers: ['phone','name','address','created'],
  orders:    ['id','phone','name','address','items','total','status','start','end','note','created'],
  payments:  ['id','orderId','phone','amount','date','slip','status','created'],
  albums:    ['id','title','cat','date','cover','photos'],
  comments:  ['id','photo','name','text','date'],
  likes:     ['photo','phone'],
  prices:    ['key','label','unit','price','img','note'],
  promos:    ['id','title','desc','active'],
  settings:  ['key','value']
};
var PUBLIC_READ = ['albums','comments','likes','prices','promos','settings'];   // ทุกคนอ่านได้
var PUBLIC_ADD  = ['orders','payments','comments','customers'];                 // ลูกค้าเพิ่มได้ (แก้/ลบไม่ได้)
var KEY = {orders:'id',payments:'id',albums:'id',comments:'id',prices:'key',promos:'id',settings:'key',customers:'phone'};

function setup() { Object.keys(TABLES).forEach(sheet); }

function doGet() { return ContentService.createTextOutput('OK'); }
function doPost(e) {
  var out, lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    out = handle(JSON.parse(e.postData.contents));
  } catch (err) { out = {ok:false, error:String(err)}; }
  finally { try { lock.releaseLock(); } catch (x) {} }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function isAdmin(token) { return !!token && CacheService.getScriptCache().get('adm_' + token) === '1'; }
function clip(v, n) { return String(v == null ? '' : v).slice(0, n); }

function handle(r) {
  var t = r.table, a = r.action, cache = CacheService.getScriptCache();

  if (a === 'login') {
    if (Number(cache.get('fails') || 0) >= 5) return {ok:false, error:'locked'};   // ผิด 5 ครั้ง ล็อก 10 นาที
    var pass = PropertiesService.getScriptProperties().getProperty('ADMIN_PASS') || '1234';
    if (String(r.phone) !== String(pass)) { cache.put('fails', String(Number(cache.get('fails') || 0) + 1), 600); return {ok:false, error:'bad'}; }
    cache.remove('fails');
    var tk = Utilities.getUuid();
    cache.put('adm_' + tk, '1', 21600);
    return {ok:true, token:tk};
  }
  var admin = isAdmin(r.token);

  if (a === 'upload') {                       // รูปเก็บใน Google Drive โฟลเดอร์ job-uploads
    if (!admin && r.kind !== 'slip') return {ok:false, error:'forbidden'};
    if (!r.data || r.data.length > 3000000) return {ok:false, error:'file too large'};
    var it = DriveApp.getFoldersByName('job-uploads'), f = it.hasNext() ? it.next() : DriveApp.createFolder('job-uploads');
    var bytes = Utilities.base64Decode(r.data.split(',')[1]);
    var file = f.createFile(Utilities.newBlob(bytes, 'image/jpeg', clip(r.kind, 10) + '_' + Date.now() + '.jpg'));
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return {ok:true, url:'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1200'};
  }

  if (!TABLES[t]) return {ok:false, error:'no table'};
  var cols = TABLES[t], sh = sheet(t);

  if (a === 'list') {
    var rows = read(sh, cols);
    if (admin || PUBLIC_READ.indexOf(t) >= 0) return {ok:true, rows:rows};
    if (!r.phone) return {ok:false, error:'phone required'};                  // ลูกค้าเห็นเฉพาะเบอร์ตัวเอง
    return {ok:true, rows: rows.filter(function(x){ return String(x.phone) === String(r.phone); })};
  }

  if (a === 'save') {
    var row = r.row || {}, kf = KEY[t];
    var all = read(sh, cols), idx = -1;
    for (var i = 0; i < all.length; i++) if (String(all[i][kf]) === String(row[kf])) idx = i;
    if (!admin) {
      if (PUBLIC_ADD.indexOf(t) < 0) return {ok:false, error:'forbidden'};
      if (idx >= 0) return {ok:true, skipped:true};                            // ลูกค้าแก้ของเดิมไม่ได้
      cols.forEach(function(c){ row[c] = clip(row[c], c === 'items' ? 8000 : 500); });
      if (t === 'orders')   { row.status = 'รอยืนยัน'; row.end = ''; if (!row.phone) return {ok:false, error:'phone required'}; }
      if (t === 'payments') { row.status = 'รอตรวจสอบ'; if (!row.phone) return {ok:false, error:'phone required'}; }
    }
    var vals = cols.map(function(c){ return row[c] == null ? '' : row[c]; });
    if (idx >= 0) sh.getRange(idx + 2, 1, 1, cols.length).setValues([vals]);
    else sh.appendRow(vals);
    return {ok:true};
  }

  if (a === 'toggleLike') {
    if (!r.phone || !r.photo) return {ok:false, error:'bad request'};
    var L = read(sheet('likes'), TABLES.likes), hit = -1;
    for (var j = 0; j < L.length; j++) if (L[j].photo == r.photo && String(L[j].phone) == String(r.phone)) hit = j;
    if (hit >= 0) sheet('likes').deleteRow(hit + 2); else sheet('likes').appendRow([r.photo, r.phone]);
    return {ok:true};
  }

  if (a === 'delete') {
    if (!admin) return {ok:false, error:'forbidden'};
    var A = read(sh, cols);
    for (var k = A.length - 1; k >= 0; k--) if (String(A[k][KEY[t]]) === String(r.id)) sh.deleteRow(k + 2);
    return {ok:true};
  }
  return {ok:false, error:'unknown action'};
}

function sheet(name) {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, sh.getMaxRows(), TABLES[name].length).setNumberFormat('@');   // เก็บเป็นข้อความ กันเบอร์โทรหายเลข 0 นำหน้า
    sh.appendRow(TABLES[name]); sh.setFrozenRows(1);
  }
  return sh;
}
function read(sh, cols) {
  var n = sh.getLastRow(); if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, cols.length).getDisplayValues().map(function(v){
    var o = {}; cols.forEach(function(c, i){ o[c] = v[i]; }); return o;
  });
}

/**
 * บอร์ดประชาสัมพันธ์ออนไลน์ภายในหน่วยงาน
 * Google Apps Script + Google Sheets + Google Drive
 *
 * เวอร์ชันนี้ทำหน้าที่เป็น API เบื้องหลังอย่างเดียว (หน้าเว็บอยู่บน GitHub Pages)
 * วิธีใช้: เปิด Google Sheet > ส่วนขยาย > Apps Script > วางไฟล์นี้เป็น Code.gs
 * (ไม่ต้องสร้างไฟล์ HTML) แล้วรัน setup() หนึ่งครั้ง
 * จากนั้น Deploy เป็น Web app: Execute as = Me, Who has access = Anyone
 */

const TZ = 'Asia/Bangkok';
const SHEET_POSTS = 'Posts';
const SHEET_LOG = 'Log';
const HEADERS = ['ID', 'สร้างเมื่อ', 'แก้ไขเมื่อ', 'หัวข้อ', 'รายละเอียด', 'หมวด', 'ปักหมุด', 'สถานะ', 'วันหมดอายุ', 'ผู้ลง', 'ไฟล์แนบ'];
const CATEGORIES = ['ข่าวด่วน', 'ประกาศ', 'กิจกรรม', 'อบรม/ประชุม', 'เอกสาร/แบบฟอร์ม', 'อื่น ๆ'];
const STATUSES = ['published', 'draft', 'hidden'];
const SHEET_CATS = 'Categories'; // รายการหมวด (ผู้ดูแลเพิ่ม/ลบได้จากหน้าเพิ่มประกาศ)
const MAX_CATS = 20;
const MAX_CAT_LEN = 30;
const MAX_FILE_BYTES = 8 * 1024 * 1024; // 8 MB ต่อไฟล์
const MAX_FILES_PER_POST = 10;
const ALLOWED_MIME = {
  'image/jpeg': 'image',
  'image/png': 'image',
  'image/webp': 'image',
  'image/gif': 'image',
  'application/pdf': 'pdf'
};
const FOLDER_NAME = 'บอร์ดประชาสัมพันธ์_ไฟล์แนบ';
const SHEET_READS = 'Reads';     // ผู้อ่านรายประกาศ (1 แถว = 1 เครื่อง/1 ประกาศ)
const SHEET_DEV = 'Devices';     // ผู้เข้าชมบอร์ด (1 แถว = 1 เครื่อง)
const READS_HEADERS = ['ID ประกาศ', 'รหัสเครื่อง', 'ชื่อผู้รับทราบ', 'เปิดอ่านครั้งแรก', 'เปิดอ่านล่าสุด', 'จำนวนครั้งที่เปิด', 'รับทราบเมื่อ'];
const DEV_HEADERS = ['รหัสเครื่อง', 'เข้าครั้งแรก', 'เข้าล่าสุด', 'จำนวนครั้งที่เข้า'];

/* ===================== ตั้งค่าเริ่มต้น ===================== */

/** รันครั้งเดียวหลังวางโค้ด: สร้างชีต หัวคอลัมน์ โฟลเดอร์ Drive และรหัสผู้ดูแลเริ่มต้น */
function setup() {
  const sp = sheet_(SHEET_POSTS);
  if (sp.getLastRow() < 1) {
    sp.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold').setBackground('#e8f0fe');
    sp.setFrozenRows(1);
  }
  // ตั้งทุกคอลัมน์เป็นข้อความ ป้องกัน Sheets แปลงวันที่เอง
  sp.getRange(1, 1, sp.getMaxRows(), HEADERS.length).setNumberFormat('@');

  const sl = sheet_(SHEET_LOG);
  if (sl.getLastRow() < 1) {
    sl.getRange(1, 1, 1, 5).setValues([['เวลา', 'การกระทำ', 'ID', 'หัวข้อ', 'ผู้ดำเนินการ']]).setFontWeight('bold').setBackground('#fce8e6');
    sl.setFrozenRows(1);
  }
  const sr = sheet_(SHEET_READS);
  if (sr.getLastRow() < 1) {
    sr.getRange(1, 1, 1, READS_HEADERS.length).setValues([READS_HEADERS]).setFontWeight('bold').setBackground('#e6f4ea');
    sr.setFrozenRows(1);
  }
  const sd = sheet_(SHEET_DEV);
  if (sd.getLastRow() < 1) {
    sd.getRange(1, 1, 1, DEV_HEADERS.length).setValues([DEV_HEADERS]).setFontWeight('bold').setBackground('#fff4e5');
    sd.setFrozenRows(1);
  }
  ensureCats_();
  folder_();
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('ADMIN_PASSWORD')) {
    // สุ่มรหัสชั่วคราว (ไม่ฝังรหัสตายตัวในโค้ด เพราะโค้ดอาจอยู่ใน repo สาธารณะ)
    const tmp = Utilities.getUuid().replace(/-/g, '').slice(0, 10);
    props.setProperty('ADMIN_PASSWORD', tmp);
    Logger.log('รหัสผู้ดูแลชั่วคราว: ' + tmp + '  (ดูได้ที่บันทึกการเรียกใช้งาน ควรเปลี่ยนเองด้วย setAdminPassword())');
  }
  Logger.log('setup เสร็จแล้ว');
}

/** แก้ข้อความในวงเล็บเป็นรหัสผู้ดูแลที่ต้องการ แล้วกด Run ฟังก์ชันนี้ */
function setAdminPassword() {
  const NEW_PASSWORD = 'ใส่รหัสผู้ดูแลที่นี่';
  if (NEW_PASSWORD.length < 6 || NEW_PASSWORD === 'ใส่รหัสผู้ดูแลที่นี่') {
    throw new Error('กรุณาแก้ NEW_PASSWORD ให้ยาวอย่างน้อย 6 ตัวอักษรก่อนรัน');
  }
  PropertiesService.getScriptProperties().setProperty('ADMIN_PASSWORD', NEW_PASSWORD);
  Logger.log('เปลี่ยนรหัสผู้ดูแลแล้ว');
}

/** (ไม่บังคับ) ตั้งรหัสผ่านสำหรับผู้อ่าน ให้เฉพาะคนที่ได้รับรหัสเปิดบอร์ดได้ ปล่อยว่างเพื่อยกเลิก */
function setViewPasscode() {
  const PASSCODE = ''; // เช่น 'rpp2569' หรือปล่อยว่างเพื่อไม่ใช้
  const props = PropertiesService.getScriptProperties();
  if (PASSCODE) props.setProperty('VIEW_PASSCODE', PASSCODE);
  else props.deleteProperty('VIEW_PASSCODE');
  Logger.log(PASSCODE ? 'ตั้งรหัสผู้อ่านแล้ว' : 'ยกเลิกรหัสผู้อ่านแล้ว');
}

/* ===================== API (หน้าเว็บบน GitHub Pages เรียกผ่าน fetch) ===================== */

/** คำสั่งที่หน้าเว็บเรียกได้ (ฟังก์ชันอื่น เช่น setup ถูกบล็อกไว้) */
const API_METHODS = {
  checkAdmin: checkAdmin,
  getPosts: getPosts,
  savePost: savePost,
  deletePost: deletePost,
  uploadFile: uploadFile,
  recordVisit: recordVisit,
  recordView: recordView,
  acknowledge: acknowledge,
  getReaders: getReaders,
  addCategory: addCategory,
  deleteCategory: deleteCategory,
  moveCategory: moveCategory
};

/** เปิดลิงก์ /exec ในเบราว์เซอร์ จะเห็นข้อความนี้ = API ทำงานอยู่ */
function doGet() {
  return json_({ ok: true, name: 'board-api', time: nowStr_() });
}

/** หน้าเว็บส่ง {fn, args} มาเป็นข้อความ JSON (ไม่ตั้ง header เพื่อเลี่ยง CORS preflight) */
function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const fn = String(req.fn || '');
    if (!Object.prototype.hasOwnProperty.call(API_METHODS, fn)) throw new Error('ไม่รู้จักคำสั่ง: ' + fn);
    const args = Array.isArray(req.args) ? req.args.slice(0, 6) : [];
    return json_({ ok: true, result: API_METHODS[fn].apply(null, args) });
  } catch (err) {
    return json_({ ok: false, error: String((err && err.message) || err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ===================== API ที่หน้าเว็บเรียก ===================== */

function checkAdmin(pwd) {
  if (!isAdmin_(pwd)) { Utilities.sleep(600); throw new Error('BAD_ADMIN'); }
  return true;
}

function getPosts(viewPass, adminPwd, deviceId) {
  const admin = !!adminPwd && isAdmin_(adminPwd);
  if (adminPwd && !admin) { Utilities.sleep(600); throw new Error('BAD_ADMIN'); }
  if (!admin) checkView_(viewPass);

  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  let posts = readPosts_().map(function (p) {
    p.expired = !!p.expireAt && p.expireAt < today;
    return p;
  });
  if (!admin) {
    posts = posts.filter(function (p) { return p.status === 'published' && !p.expired; });
  }
  posts.sort(function (a, b) {
    if (a.pinned !== b.pinned) return a.pinned ? -1 : 1;
    return a.createdAt < b.createdAt ? 1 : -1;
  });

  // สถิติการอ่านรายประกาศ + สถานะของเครื่องนี้ (0 = ยังไม่เปิด, 1 = เปิดแล้ว, 2 = รับทราบแล้ว)
  const dev = devId_(deviceId);
  const stat = {}, mine = {};
  readsData_().forEach(function (r) {
    const pid = String(r[0]);
    const s = stat[pid] || (stat[pid] = { readers: 0, opens: 0, acks: 0 });
    s.readers++;
    s.opens += Number(r[5]) || 0;
    if (r[6]) s.acks++;
    if (dev && String(r[1]) === dev) mine[pid] = r[6] ? 2 : 1;
  });
  posts.forEach(function (p) {
    const s = stat[p.id] || { readers: 0, opens: 0, acks: 0 };
    p.readers = s.readers; p.opens = s.opens; p.acks = s.acks; p.mine = mine[p.id] || 0;
  });

  const catList = cats_();
  posts.forEach(function (p) { if (p.category && catList.indexOf(p.category) < 0) catList.push(p.category); });
  return { posts: posts, categories: catList, admin: admin, site: siteStats_(today) };
}

/** นับการเข้าบอร์ด 1 ครั้งต่อ 1 session (หน้าเว็บเรียกครั้งเดียวตอนเปิด) */
function recordVisit(viewPass, deviceId) {
  checkView_(viewPass);
  const dev = devId_(deviceId);
  if (!dev) return false;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_(SHEET_DEV);
    const now = nowStr_();
    const last = sh.getLastRow();
    if (last >= 2) {
      const ids = sh.getRange(2, 1, last - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) {
        if (String(ids[i][0]) === dev) {
          const row = i + 2;
          const n = Number(sh.getRange(row, 4).getValue()) || 0;
          sh.getRange(row, 3, 1, 2).setNumberFormat('@').setValues([[now, String(n + 1)]]);
          return true;
        }
      }
    }
    sh.getRange(Math.max(last, 1) + 1, 1, 1, 4).setNumberFormat('@').setValues([[dev, now, now, '1']]);
    return true;
  } finally {
    lock.releaseLock();
  }
}

/** บันทึกว่าเครื่องนี้เปิดอ่านประกาศ (เรียกครั้งเดียวต่อ session ต่อประกาศ) */
function recordView(viewPass, id, deviceId) {
  checkView_(viewPass);
  return touchRead_(id, deviceId, '', false);
}

/** กด "รับทราบ" พร้อมชื่อ */
function acknowledge(viewPass, id, deviceId, name) {
  checkView_(viewPass);
  const nm = String(name || '').trim().slice(0, 60);
  if (!nm) throw new Error('กรุณากรอกชื่อก่อนกดรับทราบ');
  return touchRead_(id, deviceId, nm, true);
}

/** ผู้ดูแลดูรายชื่อผู้รับทราบของประกาศ */
function getReaders(pwd, id) {
  checkAdmin(pwd);
  const out = { opened: 0, acked: [] };
  readsData_().forEach(function (r) {
    if (String(r[0]) !== String(id)) return;
    out.opened++;
    if (r[6]) out.acked.push({ name: String(r[2] || '(ไม่ระบุชื่อ)'), at: String(r[6]) });
  });
  out.acked.sort(function (a, b) { return a.at < b.at ? 1 : -1; });
  return out;
}

function savePost(pwd, p) {
  checkAdmin(pwd);
  p = p || {};
  const title = String(p.title || '').trim();
  if (!title) throw new Error('กรุณากรอกหัวข้อ');
  if (title.length > 200) throw new Error('หัวข้อยาวเกิน 200 ตัวอักษร');
  const body = String(p.body || '').slice(0, 20000);
  const catList = cats_();
  const category = catList.indexOf(p.category) >= 0 ? p.category : (catList.indexOf(CATEGORIES[1]) >= 0 ? CATEGORIES[1] : catList[0]);
  const status = STATUSES.indexOf(p.status) >= 0 ? p.status : 'published';
  const expireAt = /^\d{4}-\d{2}-\d{2}$/.test(String(p.expireAt || '')) ? p.expireAt : '';
  const author = String(p.author || '').trim().slice(0, 100);
  const atts = cleanAtts_(p.attachments);
  if (atts.length > MAX_FILES_PER_POST) throw new Error('แนบไฟล์ได้ไม่เกิน ' + MAX_FILES_PER_POST + ' ไฟล์ต่อประกาศ');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_(SHEET_POSTS);
    const now = Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ssXXX");
    const row = p.id ? findRow_(sh, p.id) : 0;
    let id, createdAt, action;

    if (row) {
      const old = rowToPost_(sh.getRange(row, 1, 1, HEADERS.length).getValues()[0]);
      id = old.id;
      createdAt = old.createdAt;
      action = 'แก้ไข';
      // ลบไฟล์แนบที่ถูกเอาออกจากประกาศ
      const keep = {};
      atts.forEach(function (a) { keep[a.id] = true; });
      old.attachments.forEach(function (a) { if (!keep[a.id]) trashIfOurs_(a.id); });
    } else {
      id = Utilities.getUuid().slice(0, 8);
      createdAt = now;
      action = 'เพิ่ม';
    }

    const values = [id, createdAt, now, title, body, category, p.pinned ? 'Y' : '', status, expireAt, author, JSON.stringify(atts)];
    const target = row || (sh.getLastRow() + 1);
    sh.getRange(target, 1, 1, HEADERS.length).setNumberFormat('@').setValues([values]);
    log_(action, id, title, author);
    return { id: id };
  } finally {
    lock.releaseLock();
  }
}

/** เพิ่มหมวดใหม่ (ผู้ดูแล) คืนรายการหมวดทั้งหมด */
function addCategory(pwd, name) {
  checkAdmin(pwd);
  name = String(name || '').replace(/\s+/g, ' ').trim();
  if (!name) throw new Error('กรุณากรอกชื่อหมวด');
  if (name.length > MAX_CAT_LEN) throw new Error('ชื่อหมวดยาวเกิน ' + MAX_CAT_LEN + ' ตัวอักษร');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ensureCats_();
    const list = cats_();
    if (list.some(function (x) { return x.toLowerCase() === name.toLowerCase(); })) throw new Error('มีหมวด "' + name + '" อยู่แล้ว');
    if (list.length >= MAX_CATS) throw new Error('เพิ่มหมวดได้ไม่เกิน ' + MAX_CATS + ' หมวด');
    sh.getRange(sh.getLastRow() + 1, 1).setNumberFormat('@').setValue(name);
    log_('เพิ่มหมวด', '', name, '');
    return cats_();
  } finally {
    lock.releaseLock();
  }
}

/** ลบหมวด (ผู้ดูแล) ลบได้เฉพาะหมวดที่ไม่มีประกาศใช้อยู่ */
function deleteCategory(pwd, name) {
  checkAdmin(pwd);
  name = String(name || '');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ensureCats_();
    const list = cats_();
    const idx = list.indexOf(name);
    if (idx < 0) throw new Error('ไม่พบหมวดนี้');
    if (list.length <= 1) throw new Error('ต้องมีอย่างน้อย 1 หมวด');
    const used = readPosts_().filter(function (p) { return p.category === name; }).length;
    if (used) throw new Error('ยังมีประกาศในหมวด "' + name + '" อยู่ ' + used + ' รายการ กรุณาย้ายหรือลบประกาศเหล่านั้นก่อน');
    sh.deleteRow(idx + 2);
    log_('ลบหมวด', '', name, '');
    return cats_();
  } finally {
    lock.releaseLock();
  }
}

/** เลื่อนลำดับหมวด (ผู้ดูแล) dir = -1 เลื่อนไปทางซ้าย/ขึ้น, 1 เลื่อนไปทางขวา/ลง */
function moveCategory(pwd, name, dir) {
  checkAdmin(pwd);
  const step = Number(dir) < 0 ? -1 : 1;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ensureCats_();
    const list = cats_();
    const i = list.indexOf(String(name || ''));
    if (i < 0) throw new Error('ไม่พบหมวดนี้');
    const j = i + step;
    if (j < 0 || j >= list.length) return list;
    const t = list[i]; list[i] = list[j]; list[j] = t;
    const last = sh.getLastRow();
    if (last >= 2) sh.getRange(2, 1, last - 1, 1).clearContent();
    sh.getRange(2, 1, list.length, 1).setNumberFormat('@').setValues(list.map(function (x) { return [x]; }));
    log_('เรียงหมวด', '', name, '');
    return cats_();
  } finally {
    lock.releaseLock();
  }
}

function deletePost(pwd, id) {
  checkAdmin(pwd);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_(SHEET_POSTS);
    const row = findRow_(sh, id);
    if (!row) throw new Error('ไม่พบประกาศนี้ (อาจถูกลบไปแล้ว)');
    const old = rowToPost_(sh.getRange(row, 1, 1, HEADERS.length).getValues()[0]);
    old.attachments.forEach(function (a) { trashIfOurs_(a.id); });
    sh.deleteRow(row);
    deleteReads_(old.id);
    log_('ลบ', old.id, old.title, old.author);
    return true;
  } finally {
    lock.releaseLock();
  }
}

/** รับไฟล์ (base64) จากหน้าเว็บ แล้วเก็บลง Drive */
function uploadFile(pwd, f) {
  checkAdmin(pwd);
  f = f || {};
  const kind = ALLOWED_MIME[f.mime];
  if (!kind) throw new Error('รองรับเฉพาะรูปภาพ (JPG/PNG/WebP/GIF) และ PDF');
  const bytes = Utilities.base64Decode(String(f.data || ''));
  if (!bytes.length) throw new Error('ไฟล์ว่างเปล่า');
  if (bytes.length > MAX_FILE_BYTES) throw new Error('ไฟล์ใหญ่เกิน ' + (MAX_FILE_BYTES / 1048576) + ' MB');
  const name = String(f.name || 'file').replace(/[\\\/:*?"<>|]/g, '_').slice(0, 120);
  const file = folder_().createFile(Utilities.newBlob(bytes, f.mime, name));
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {
    // บางโดเมนห้ามแชร์สาธารณะ ผู้ที่อยู่ในโดเมนยังเปิดได้ตามสิทธิ์ของโฟลเดอร์
    Logger.log('setSharing ไม่สำเร็จ: ' + e);
  }
  return { id: file.getId(), name: name, type: kind, mime: f.mime };
}

/* ===================== ฟังก์ชันภายใน ===================== */

function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k); }

const MAX_ADMIN_FAILS = 10;      // ผิดได้กี่ครั้ง
const ADMIN_LOCK_SECONDS = 600;  // แล้วล็อกกี่วินาที (10 นาที)

function isAdmin_(pwd) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('adm_fail') || 0);
  if (fails >= MAX_ADMIN_FAILS) throw new Error('ลองรหัสผู้ดูแลผิดหลายครั้ง กรุณารอ 10 นาทีแล้วลองใหม่');
  const p = prop_('ADMIN_PASSWORD');
  const ok = !!p && String(pwd || '') === p;
  if (!ok) cache.put('adm_fail', String(fails + 1), ADMIN_LOCK_SECONDS);
  else if (fails) cache.remove('adm_fail');
  return ok;
}

function checkView_(pass) {
  const req = prop_('VIEW_PASSCODE');
  if (req && String(pass || '') !== req) {
    if (pass) Utilities.sleep(600);
    throw new Error('NEED_PASSCODE');
  }
}

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function sheet_(name) {
  const ss = ss_();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) { /* สร้างใหม่ด้านล่าง */ }
  }
  const f = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}

function trashIfOurs_(fileId) {
  try {
    const file = DriveApp.getFileById(fileId);
    const fid = folder_().getId();
    const parents = file.getParents();
    while (parents.hasNext()) {
      if (parents.next().getId() === fid) { file.setTrashed(true); return; }
    }
  } catch (e) { Logger.log('trashIfOurs_: ' + e); }
}

function cleanAtts_(arr) {
  if (!Array.isArray(arr)) return [];
  return arr.map(function (a) {
    return {
      id: String((a && a.id) || '').replace(/[^\w-]/g, ''),
      name: String((a && a.name) || 'ไฟล์').slice(0, 120),
      type: a && a.type === 'pdf' ? 'pdf' : 'image',
      mime: String((a && a.mime) || '')
    };
  }).filter(function (a) { return a.id; });
}

function str_(v, fmt) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, fmt || "yyyy-MM-dd'T'HH:mm:ssXXX");
  return v == null ? '' : String(v);
}

function rowToPost_(r) {
  let att = [];
  try { att = JSON.parse(r[10] || '[]'); } catch (e) { att = []; }
  return {
    id: String(r[0]),
    createdAt: str_(r[1]),
    updatedAt: str_(r[2]),
    title: String(r[3] || ''),
    body: String(r[4] || ''),
    category: String(r[5] || ''),
    pinned: String(r[6]).toUpperCase() === 'Y' || r[6] === true,
    status: String(r[7] || 'published'),
    expireAt: str_(r[8], 'yyyy-MM-dd'),
    author: String(r[9] || ''),
    attachments: att
  };
}

function readPosts_() {
  const sh = sheet_(SHEET_POSTS);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, HEADERS.length).getValues()
    .filter(function (r) { return r[0]; })
    .map(rowToPost_);
}

function findRow_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) return i + 2;
  }
  return 0;
}

/** รายการหมวดจากชีต Categories (ถ้ายังไม่มีชีตให้ใช้ค่าเริ่มต้น) */
function cats_() {
  const sh = ss_().getSheetByName(SHEET_CATS);
  if (!sh || sh.getLastRow() < 2) return CATEGORIES.slice();
  const list = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues()
    .map(function (r) { return String(r[0]).trim(); })
    .filter(Boolean);
  return list.length ? list : CATEGORIES.slice();
}

/** สร้างชีต Categories และใส่หมวดเริ่มต้นถ้ายังว่าง */
function ensureCats_() {
  const sh = sheet_(SHEET_CATS);
  if (sh.getLastRow() < 1) {
    sh.getRange(1, 1).setValue('หมวด').setFontWeight('bold').setBackground('#f3e8ff');
    sh.setFrozenRows(1);
  }
  if (sh.getLastRow() < 2) {
    sh.getRange(2, 1, CATEGORIES.length, 1).setNumberFormat('@').setValues(CATEGORIES.map(function (x) { return [x]; }));
  }
  return sh;
}

function nowStr_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }

function devId_(d) { return String(d || '').replace(/[^\w-]/g, '').slice(0, 40); }

function readsData_() {
  const sh = sheet_(SHEET_READS);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, READS_HEADERS.length).getValues().filter(function (r) { return r[0]; });
}

function siteStats_(today) {
  const sh = sheet_(SHEET_DEV);
  const last = sh.getLastRow();
  const s = { visitors: 0, visits: 0, today: 0 };
  if (last < 2) return s;
  sh.getRange(2, 1, last - 1, 4).getValues().forEach(function (r) {
    if (!r[0]) return;
    s.visitors++;
    s.visits += Number(r[3]) || 0;
    if (str_(r[2], 'yyyy-MM-dd HH:mm:ss').slice(0, 10) === today) s.today++;
  });
  return s;
}

/** เพิ่ม/อัปเดตแถวผู้อ่าน; ack=true คือกดรับทราบ (ไม่นับเป็นการเปิดเพิ่ม) */
function touchRead_(id, deviceId, name, ack) {
  const dev = devId_(deviceId);
  id = String(id || '');
  if (!dev || !id) return false;
  if (!findRow_(sheet_(SHEET_POSTS), id)) return false;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_(SHEET_READS);
    const now = nowStr_();
    const last = sh.getLastRow();
    let row = 0;
    if (last >= 2) {
      const keys = sh.getRange(2, 1, last - 1, 2).getValues();
      for (let i = 0; i < keys.length; i++) {
        if (String(keys[i][0]) === id && String(keys[i][1]) === dev) { row = i + 2; break; }
      }
    }
    if (!row) {
      sh.getRange(Math.max(last, 1) + 1, 1, 1, 7).setNumberFormat('@')
        .setValues([[id, dev, ack ? name : '', now, now, '1', ack ? now : '']]);
      return true;
    }
    const cur = sh.getRange(row, 1, 1, 7).getValues()[0];
    if (ack) {
      sh.getRange(row, 3).setNumberFormat('@').setValue(name);
      sh.getRange(row, 7).setNumberFormat('@').setValue(cur[6] ? String(cur[6]) : now);
    } else {
      sh.getRange(row, 5, 1, 2).setNumberFormat('@').setValues([[now, String((Number(cur[5]) || 0) + 1)]]);
    }
    return true;
  } finally {
    lock.releaseLock();
  }
}

function deleteReads_(id) {
  const sh = sheet_(SHEET_READS);
  const last = sh.getLastRow();
  if (last < 2) return;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0]) === String(id)) sh.deleteRow(i + 2);
  }
}

function log_(action, id, title, who) {
  const sl = sheet_(SHEET_LOG);
  sl.appendRow([Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'), action, id, title, who || '']);
}

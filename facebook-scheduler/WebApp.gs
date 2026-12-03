/**
 * ปาล์มดี – เว็บแอปจัดการโพสต์ (เปิดบนมือถือได้ ให้แอดมินใช้แทนได้)
 *
 * ใช้ชีต Posts / Pages / token เพจ / โฟลเดอร์รูป ชุดเดียวกับ Code.gs
 * สิทธิ์เข้าใช้: อีเมลที่อยู่ใน Script Properties > ADMIN_EMAILS (คั่นด้วย ,)
 */

function doGet() {
  const email = currentEmail_();
  if (!isAdmin_(email)) {
    return HtmlService.createHtmlOutput(
      '<meta name="viewport" content="width=device-width,initial-scale=1">' +
      '<div style="font-family:sans-serif;padding:24px;line-height:1.6">' +
      '<h3>ยังไม่มีสิทธิ์เข้าใช้งาน</h3>' +
      '<p>บัญชี <b>' + escapeHtml_(email || '(ไม่ทราบอีเมล)') + '</b> ยังไม่ได้รับสิทธิ์</p>' +
      '<p>ให้เจ้าของเพจเพิ่มอีเมลนี้ใน Script Properties ชื่อ <code>ADMIN_EMAILS</code> ' +
      'และแชร์ Google Sheet กับโฟลเดอร์รูปให้เป็น "ผู้แก้ไข"</p></div>'
    ).setTitle('ปาล์มดี');
  }
  const t = HtmlService.createTemplateFromFile('App');
  t.userEmail = email;
  return t.evaluate()
    .setTitle('ปาล์มดี – ตารางโพสต์')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

// ---------------------------------------------------------------- สิทธิ์

function currentEmail_() {
  try { return Session.getActiveUser().getEmail() || ''; } catch (e) { return ''; }
}

function isAdmin_(email) {
  if (!email) return false;
  const raw = PropertiesService.getScriptProperties().getProperty('ADMIN_EMAILS') || '';
  return raw.toLowerCase().split(/[\s,;]+/).filter(String).indexOf(email.toLowerCase()) !== -1;
}

function requireAdmin_() {
  const email = currentEmail_();
  if (!isAdmin_(email)) throw new Error('บัญชีนี้ไม่มีสิทธิ์ใช้งาน');
  return email;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20 * 1000)) throw new Error('มีคนกำลังบันทึกอยู่ ลองใหม่อีกสักครู่');
  try { return fn(); } finally { lock.releaseLock(); }
}

// ---------------------------------------------------------------- API ที่หน้าแอปเรียก

/** ข้อมูลทั้งหมดสำหรับหน้าปฏิทิน */
function api_getData() {
  const email = requireAdmin_();
  const sheet = getSheet_(CONFIG.SHEET_POSTS);
  const ssTz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const pagesMap = readPages_();
  const pages = Object.keys(pagesMap).map(function (k) {
    return { key: pagesMap[k].key, name: pagesMap[k].name };
  });
  const index = folderIndex_();
  const posts = [];
  const last = sheet.getLastRow();
  if (last >= 2) {
    const range = sheet.getRange(2, 1, last - 1, POST_HEADERS.length);
    const values = range.getValues();
    const display = range.getDisplayValues();
    for (let i = 0; i < values.length; i++) {
      if (!String(values[i][COL.PAGE - 1]).trim() && !String(values[i][COL.CAPTION - 1]).trim()) continue;
      posts.push(rowToClient_(i + 2, values[i], display[i], ssTz, index));
    }
  }
  return { email: email, pages: pages, times: CONFIG.DEFAULT_TIMES, posts: posts };
}

/**
 * บันทึกโพสต์ (แก้ หรือเพิ่มใหม่) แล้วตั้งเวลาเข้า Facebook ทันที
 * p = { row?, expect?, page, date:'yyyy-MM-dd', time:'HH:mm', caption, image?: {base64, mimeType} }
 */
function api_savePost(p) {
  const email = requireAdmin_();
  const pages = readPages_();
  pageOfKey_(p.page, pages);
  const date = toYmd_(p.date, CONFIG.TZ);
  const time = normTime_(p.time);
  const caption = String(p.caption || '').trim();

  // อัปโหลดรูปก่อนล็อก (ใช้เวลานาน)
  let newImageId = null;
  if (p.image && p.image.base64) {
    const folder = getImageFolder_();
    if (!folder) throw new Error('ยังไม่ได้ตั้ง IMAGE_FOLDER_ID ใน Script Properties');
    const ext = /png/.test(p.image.mimeType) ? 'png' : 'jpg';
    const name = p.page + '_' + date + '_' + time.replace(':', '') + '_' + Date.now() + '.' + ext;
    const blob = Utilities.newBlob(Utilities.base64Decode(p.image.base64), p.image.mimeType || 'image/jpeg', name);
    newImageId = folder.createFile(blob).getId();
  }

  return withLock_(function () {
    const sheet = getSheet_(CONFIG.SHEET_POSTS);
    let rowNum = p.row;
    if (rowNum) {
      verifyRow_(sheet, rowNum, p.expect);
      unscheduleRow_(sheet, rowNum);
    } else {
      rowNum = sheet.getLastRow() + 1;
      sheet.getRange(rowNum, COL.TIME).setNumberFormat('@');
      sheet.getRange(rowNum, COL.POST_ID).setNumberFormat('@');
    }
    sheet.getRange(rowNum, COL.PAGE, 1, 4).setValues([[p.page, date, time, caption]]);
    if (newImageId) sheet.getRange(rowNum, COL.IMAGE).setValue(newImageId);
    SpreadsheetApp.flush();
    const result = scheduleRow_(sheet, rowNum);
    if (result.status === STATUS.ERROR) {
      sheet.getRange(rowNum, COL.NOTE).setValue(result.note + ' (แก้โดย ' + email + ')');
    }
    return readRowForClient_(sheet, rowNum);
  });
}

/** ยกเลิกโพสต์ (ลบออกจากตารางของ Facebook ถ้าตั้งเวลาไว้แล้ว) */
function api_cancelPost(p) {
  const email = requireAdmin_();
  return withLock_(function () {
    const sheet = getSheet_(CONFIG.SHEET_POSTS);
    verifyRow_(sheet, p.row, p.expect);
    unscheduleRow_(sheet, p.row);
    sheet.getRange(p.row, COL.STATUS, 1, 3).setValues([[STATUS.CANCELLED, '',
      'ยกเลิกโดย ' + email + ' ' + Utilities.formatDate(new Date(), CONFIG.TZ, 'd MMM yyyy HH:mm')]]);
    SpreadsheetApp.flush();
    return readRowForClient_(sheet, p.row);
  });
}

/** ตั้งเวลาทุกแถวที่พร้อม (เหมือนเมนูในชีต) */
function api_scheduleAll() {
  requireAdmin_();
  return withLock_(function () { return processPosts_(true); });
}

/** รูปย่อสำหรับแสดงในปฏิทิน: { id: dataUrl | null } */
function api_getThumbs(ids) {
  requireAdmin_();
  const out = {};
  (ids || []).slice(0, 40).forEach(function (id) {
    try {
      const thumb = DriveApp.getFileById(id).getThumbnail();
      out[id] = thumb ? 'data:image/png;base64,' + Utilities.base64Encode(thumb.getBytes()) : null;
    } catch (e) {
      out[id] = null;
    }
  });
  return out;
}

/** รูปเต็ม (สำหรับหน้าแก้ไข) */
function api_getImage(id) {
  requireAdmin_();
  const blob = DriveApp.getFileById(id).getBlob();
  return 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
}

// ---------------------------------------------------------------- ตัวช่วย

/** ตั้งเวลา 1 แถวแล้วเขียนผลลงชีต */
function scheduleRow_(sheet, rowNum) {
  const range = sheet.getRange(rowNum, 1, 1, POST_HEADERS.length);
  const row = range.getValues()[0];
  const disp = range.getDisplayValues()[0];
  const r = evaluateRow_(row, disp[COL.TIME - 1], buildContext_(), true);
  sheet.getRange(rowNum, COL.STATUS, 1, 3).setValues([[r.status, r.postId, r.note]]);
  SpreadsheetApp.flush();
  return r;
}

/** ถ้าแถวนี้ตั้งเวลาใน Facebook ไว้แล้ว ให้ลบออกก่อน แล้วล้างสถานะ */
function unscheduleRow_(sheet, rowNum) {
  const vals = sheet.getRange(rowNum, 1, 1, POST_HEADERS.length).getDisplayValues()[0];
  const status = vals[COL.STATUS - 1].trim();
  const postId = vals[COL.POST_ID - 1].trim();
  if (status === STATUS.DONE && postId) {
    if (!/^\d+(_\d+)?$/.test(postId)) {
      throw new Error('Post ID ของแถวนี้อ่านไม่ได้ (' + postId + ') ให้ลบโพสต์นี้ใน Meta Business Suite > Planner ก่อน ' +
        'แล้วลบคำว่า "ตั้งเวลาแล้ว" ในชีตแถว ' + rowNum + ' จากนั้นค่อยแก้ในแอป');
    }
    const page = pageOfKey_(vals[COL.PAGE - 1], readPages_());
    deleteScheduled_(postId, tokenOf_(page, PropertiesService.getScriptProperties()));
  }
  sheet.getRange(rowNum, COL.STATUS, 1, 3).setValues([['', '', '']]);
}

/** ลบโพสต์ที่ตั้งเวลาไว้ (รองรับทั้ง id ของรูปและ id ของโพสต์) */
function deleteScheduled_(id, token) {
  let target = id;
  try {
    const info = graphGet_(id, { fields: 'page_story_id', access_token: token });
    if (info.page_story_id) target = info.page_story_id;
  } catch (e) { /* ไม่ใช่รูป ใช้ id เดิม */ }
  try {
    graphDelete_(target, token);
  } catch (e) {
    if (target === id) throw new Error('ลบโพสต์เดิมใน Facebook ไม่สำเร็จ: ' + e.message);
    graphDelete_(id, token);
  }
}

/** กันแก้ผิดแถว ถ้ามีคนแก้ชีตไปแล้วระหว่างนั้น */
function verifyRow_(sheet, rowNum, expect) {
  if (!expect) return;
  const ssTz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const range = sheet.getRange(rowNum, 1, 1, 3);
  const v = range.getValues()[0];
  const d = range.getDisplayValues()[0];
  let ymd = '', hm = '';
  try { ymd = toYmd_(v[1], ssTz); } catch (e) { /* ว่าง */ }
  try { hm = normTime_(d[2]); } catch (e) { /* ว่าง */ }
  if (String(v[0]).trim() !== expect.page || ymd !== expect.date || hm !== expect.time) {
    throw new Error('ข้อมูลแถวนี้ถูกแก้จากที่อื่นแล้ว กรุณากดรีเฟรชแล้วลองใหม่');
  }
}

function readRowForClient_(sheet, rowNum) {
  const range = sheet.getRange(rowNum, 1, 1, POST_HEADERS.length);
  return rowToClient_(rowNum, range.getValues()[0], range.getDisplayValues()[0],
    SpreadsheetApp.getActive().getSpreadsheetTimeZone(), folderIndex_());
}

function rowToClient_(rowNum, v, d, ssTz, index) {
  let date = '', time = '';
  try { date = toYmd_(v[COL.DATE - 1], ssTz); } catch (e) { /* ว่าง */ }
  try { time = normTime_(d[COL.TIME - 1]); } catch (e) { /* ว่าง */ }
  const image = String(v[COL.IMAGE - 1]).trim();
  return {
    row: rowNum,
    page: String(v[COL.PAGE - 1]).trim(),
    date: date,
    time: time,
    caption: String(v[COL.CAPTION - 1]),
    image: image,
    imageId: imageIdOf_(image, index),
    status: String(d[COL.STATUS - 1]).trim(),
    postId: String(d[COL.POST_ID - 1]).trim(),
    note: String(d[COL.NOTE - 1]).trim(),
  };
}

/** ชื่อไฟล์ในโฟลเดอร์รูป -> file id */
function folderIndex_() {
  const index = {};
  const folder = getImageFolder_();
  if (!folder) return index;
  const it = folder.getFiles();
  while (it.hasNext()) {
    const f = it.next();
    index[f.getName()] = f.getId();
  }
  return index;
}

function imageIdOf_(val, index) {
  if (!val) return null;
  const m = val.match(/\/d\/([\w-]{20,})/) || val.match(/[?&]id=([\w-]{20,})/);
  if (m) return m[1];
  if (index[val]) return index[val];
  if (/^[\w-]{25,}$/.test(val)) return val;
  return null;
}

function escapeHtml_(s) {
  return String(s).replace(/[&<>"']/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
  });
}

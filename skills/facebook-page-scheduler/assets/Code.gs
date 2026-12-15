/**
 * ตั้งเวลาโพสต์ Facebook หลายเพจจาก Google Sheet
 *
 * วิธีใช้: วางไฟล์นี้ใน Extensions > Apps Script ของ Google Sheet
 * แก้ค่าใน BRAND ด้านล่างให้เป็นของร้าน/เพจตัวเอง
 * แล้วใช้เมนูที่แถบด้านบนของชีต
 *
 * ค่าลับ (token, app secret) เก็บใน Script Properties เท่านั้น ห้ามใส่ในชีต
 */

// ---- ข้อมูลร้าน/เพจ (ไม่ใช่ความลับ แก้ได้เลย) ----
const BRAND = {
  NAME: 'ตารางโพสต์เพจ',          // ชื่อเมนูในชีต และหัวแอปมือถือ
  ICON: '📅',
  PRODUCT: '',                     // สินค้า/บริการหลัก ใช้ในคำสั่งสร้างรูป เช่น 'กาแฟดริปบ้านสวน'
  FOOTER: '',                      // แถบล่างของรูป เช่น 'ร้าน... • โทร. 08x-xxx-xxxx • LINE: @...'
  PAGE_THEMES: {                   // โทนสี/สไตล์รูปประจำแต่ละเพจ (รหัสต้องตรงกับชีต Pages)
    // P1: 'เขียว – ทอง สไตล์อินโฟกราฟิก',
  },
  PROMPT_RULES: 'ใช้รูปสินค้าจริงตามที่แนบ ห้ามแต่งข้อความบนแพ็กเกจเอง ห้ามรับประกันผลลัพธ์เกินจริง สะกดภาษาไทยให้ถูกต้องทุกคำ',
};

const CONFIG = {
  GRAPH_VERSION: 'v23.0',       // เวอร์ชัน Facebook Graph API (อัปเดตได้ถ้า Meta เลิกใช้)
  TZ: 'Asia/Bangkok',
  TZ_OFFSET: '+07:00',
  SHEET_POSTS: 'Posts',
  SHEET_PAGES: 'Pages',
  MIN_MINUTES_AHEAD: 15,        // Facebook ต้องตั้งล่วงหน้าอย่างน้อย 10 นาที
  MAX_DAYS_AHEAD: 29,           // และไม่เกิน 30 วัน
  MAX_RUN_MS: 4.5 * 60 * 1000,  // Apps Script รันได้ครั้งละ 6 นาที เผื่อไว้
  DEFAULT_TIMES: ['08:00', '17:00'],
};

const COL = { PAGE: 1, DATE: 2, TIME: 3, CAPTION: 4, IMAGE: 5, STATUS: 6, POST_ID: 7, NOTE: 8 };
const POST_HEADERS = ['เพจ', 'วันที่', 'เวลา', 'แคปชั่น', 'รูป (ชื่อไฟล์ หรือ ลิงก์ Drive)', 'สถานะ', 'Post ID', 'หมายเหตุ'];
const PAGE_HEADERS = ['รหัสเพจ (ใช้ในชีต Posts)', 'ชื่อเพจบน Facebook', 'Page ID'];
const STATUS = { DONE: 'ตั้งเวลาแล้ว', READY: 'พร้อม', WAIT: 'รอคิว', ERROR: 'ผิดพลาด', CANCELLED: 'ยกเลิกแล้ว' };

// ---------------------------------------------------------------- เมนู

function onOpen() {
  SpreadsheetApp.getUi().createMenu(BRAND.NAME)
    .addItem('1) สร้างชีตเริ่มต้น', 'createSheets')
    .addItem('2) เชื่อมเพจ Facebook', 'setupPageTokens')
    .addItem('3) สร้างตารางว่างทั้งเดือน (ถ้าต้องการ)', 'prefillMonth')
    .addSeparator()
    .addItem('ตรวจข้อมูล (ยังไม่โพสต์)', 'validatePosts')
    .addItem('ตั้งเวลาโพสต์ทุกแถวที่พร้อม', 'schedulePosts')
    .addSeparator()
    .addItem('เปิดระบบตั้งเวลาอัตโนมัติทุกวัน', 'installDailyTrigger')
    .addToUi();
}

// ---------------------------------------------------------------- 1) ชีตเริ่มต้น

function createSheets() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(CONFIG.TZ);

  const posts = ss.getSheetByName(CONFIG.SHEET_POSTS) || ss.insertSheet(CONFIG.SHEET_POSTS);
  posts.getRange(1, 1, 1, POST_HEADERS.length).setValues([POST_HEADERS]).setFontWeight('bold');
  posts.setFrozenRows(1);
  posts.getRange('C:C').setNumberFormat('@');       // เวลาเป็นข้อความ เช่น 08:00
  posts.getRange('G:G').setNumberFormat('@');       // Post ID ยาว ต้องเป็นข้อความ ไม่งั้นกลายเป็น 1.14E+15
  posts.getRange('B:B').setNumberFormat('yyyy-mm-dd');
  posts.setColumnWidth(COL.CAPTION, 400);
  posts.getRange('D:D').setWrap(true);

  const pages = ss.getSheetByName(CONFIG.SHEET_PAGES) || ss.insertSheet(CONFIG.SHEET_PAGES);
  pages.getRange(1, 1, 1, PAGE_HEADERS.length).setValues([PAGE_HEADERS]).setFontWeight('bold');
  pages.setFrozenRows(1);
  pages.getRange('C:C').setNumberFormat('@');

  notify_('สร้างชีต Posts และ Pages แล้ว');
}

// ---------------------------------------------------------------- 2) เชื่อมเพจ

/**
 * ต้องใส่ใน Script Properties ก่อน: APP_ID, APP_SECRET, USER_TOKEN
 * ฟังก์ชันนี้แลก USER_TOKEN เป็น token ระยะยาว แล้วดึง token ของทุกเพจ
 * (token เพจที่ได้จะไม่หมดอายุ ตราบใดที่ไม่เปลี่ยนรหัสผ่าน/ถอนสิทธิ์แอป)
 */
function setupPageTokens() {
  const props = PropertiesService.getScriptProperties();
  const appId = props.getProperty('APP_ID');
  const appSecret = props.getProperty('APP_SECRET');
  const userToken = props.getProperty('USER_TOKEN');
  if (!appId || !appSecret || !userToken) {
    throw new Error('ใส่ APP_ID, APP_SECRET และ USER_TOKEN ใน Script Properties ก่อน (ดูคู่มือขั้นที่ 3)');
  }

  const exchanged = graphGet_('oauth/access_token', {
    grant_type: 'fb_exchange_token',
    client_id: appId,
    client_secret: appSecret,
    fb_exchange_token: userToken,
  });
  const accounts = graphGet_('me/accounts', {
    fields: 'id,name,access_token',
    limit: 100,
    access_token: exchanged.access_token,
  });
  const pages = accounts.data || [];
  if (!pages.length) {
    throw new Error('ไม่พบเพจ: ตอนขอ token ต้องติ๊กเลือกเพจทั้ง 4 เพจ และให้สิทธิ์ pages_show_list, pages_manage_posts, pages_read_engagement');
  }

  const sheet = getSheet_(CONFIG.SHEET_PAGES);
  const existingKeyById = {};
  const last = sheet.getLastRow();
  if (last >= 2) {
    sheet.getRange(2, 1, last - 1, 3).getDisplayValues().forEach(function (r) {
      if (r[2]) existingKeyById[r[2]] = r[0];
    });
    sheet.getRange(2, 1, last - 1, 3).clearContent();
  }
  const rows = pages.map(function (p) {
    return [existingKeyById[p.id] || p.name, p.name, p.id];
  });
  sheet.getRange(2, 3, rows.length, 1).setNumberFormat('@');
  sheet.getRange(2, 1, rows.length, 3).setValues(rows);

  pages.forEach(function (p) {
    props.setProperty('PAGE_TOKEN_' + p.id, p.access_token);
  });
  props.deleteProperty('USER_TOKEN'); // ไม่ต้องเก็บ token ส่วนตัวไว้อีก

  notify_('เชื่อมแล้ว ' + pages.length + ' เพจ: ' + pages.map(function (p) { return p.name; }).join(', ') +
    '\nแก้ "รหัสเพจ" ในชีต Pages ให้สั้นได้ (เช่น P1–P4) แล้วใช้รหัสนั้นในชีต Posts');
}

// ---------------------------------------------------------------- 3) ตารางว่างทั้งเดือน

/** สร้างแถว เพจ × วัน × เวลา (08:00, 17:00) ไว้ให้วางแคปชั่นกับชื่อรูป */
function prefillMonth() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('สร้างตารางทั้งเดือน', 'พิมพ์ปี-เดือน (ค.ศ.) เช่น 2026-12', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const m = res.getResponseText().trim().match(/^(\d{4})-(\d{1,2})$/);
  if (!m) throw new Error('รูปแบบไม่ถูกต้อง ต้องเป็น เช่น 2026-12');
  const year = +m[1], month = +m[2];

  const pageKeys = Object.keys(readPages_());
  if (!pageKeys.length) throw new Error('ยังไม่มีเพจในชีต Pages (ทำขั้นที่ 2 ก่อน)');

  const days = new Date(Date.UTC(year, month, 0)).getUTCDate();
  const rows = [];
  for (let d = 1; d <= days; d++) {
    const ymd = year + '-' + pad_(month) + '-' + pad_(d);
    const date = new Date(ymd + 'T00:00:00' + CONFIG.TZ_OFFSET);
    CONFIG.DEFAULT_TIMES.forEach(function (t) {
      pageKeys.forEach(function (k) {
        rows.push([k, date, t, '', '', '', '', '']);
      });
    });
  }
  const sheet = getSheet_(CONFIG.SHEET_POSTS);
  const start = Math.max(sheet.getLastRow(), 1) + 1;
  sheet.getRange(start, COL.TIME, rows.length, 1).setNumberFormat('@');
  sheet.getRange(start, 1, rows.length, POST_HEADERS.length).setValues(rows);
  notify_('เพิ่ม ' + rows.length + ' แถว (' + pageKeys.length + ' เพจ × ' + days + ' วัน × ' + CONFIG.DEFAULT_TIMES.length + ' รอบ)');
}

// ---------------------------------------------------------------- ตรวจ / ตั้งเวลา

function validatePosts() {
  processPosts_(false);
}

function schedulePosts() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10 * 1000)) {
    notify_('มีการตั้งเวลาโพสต์กำลังทำงานอยู่ ลองใหม่อีกสักครู่');
    return;
  }
  try {
    processPosts_(true);
  } finally {
    lock.releaseLock();
  }
}

function processPosts_(doPost) {
  const started = Date.now();
  const sheet = getSheet_(CONFIG.SHEET_POSTS);
  const last = sheet.getLastRow();
  if (last < 2) { notify_('ชีต Posts ยังไม่มีข้อมูล'); return 'ชีต Posts ยังไม่มีข้อมูล'; }

  const range = sheet.getRange(2, 1, last - 1, POST_HEADERS.length);
  const values = range.getValues();
  const display = range.getDisplayValues();
  const ctx = buildContext_();

  const count = { done: 0, ready: 0, wait: 0, error: 0, skipped: 0 };
  let outOfTime = false;

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const rowNum = i + 2;
    const st = String(row[COL.STATUS - 1]).trim();
    if (st === STATUS.DONE || st === STATUS.CANCELLED) { count.skipped++; continue; }
    if (!String(row[COL.PAGE - 1]).trim() && !String(row[COL.CAPTION - 1]).trim()) continue; // แถวว่าง

    if (doPost && Date.now() - started > CONFIG.MAX_RUN_MS) { outOfTime = true; break; }

    const r = evaluateRow_(row, display[i][COL.TIME - 1], ctx, doPost);
    count[r.kind]++;
    sheet.getRange(rowNum, COL.STATUS, 1, 3).setValues([[r.status, r.postId, r.note]]);
    if (doPost) SpreadsheetApp.flush(); // บันทึกทันทีทีละแถว กันโพสต์ซ้ำ
  }

  if (outOfTime) scheduleContinuation_();

  const msg = doPost
    ? 'ตั้งเวลาแล้ว ' + count.done + ' โพสต์ | รอคิว ' + count.wait + ' | ผิดพลาด ' + count.error +
      (outOfTime ? '\nยังเหลืออีก ระบบจะทำต่อเองใน 1 นาที' : '')
    : 'พร้อมโพสต์ ' + count.ready + ' | รอคิว (เกิน 29 วัน) ' + count.wait + ' | ผิดพลาด ' + count.error +
      ' | ตั้งเวลาไปแล้ว ' + count.skipped + '\nดูรายละเอียดในคอลัมน์ "หมายเหตุ"';
  notify_(msg);
  return msg;
}

/** ข้อมูลที่ใช้ร่วมกันตอนตรวจ/ตั้งเวลาหลายแถว */
function buildContext_() {
  const nowSec = Math.floor(Date.now() / 1000);
  return {
    pages: readPages_(),
    index: null, // ชื่อไฟล์รูป -> id สร้างเมื่อต้องใช้ครั้งแรก
    props: PropertiesService.getScriptProperties(),
    ssTz: SpreadsheetApp.getActive().getSpreadsheetTimeZone(),
    minSec: nowSec + CONFIG.MIN_MINUTES_AHEAD * 60,
    maxSec: nowSec + CONFIG.MAX_DAYS_AHEAD * 86400,
  };
}

/**
 * ตรวจ (และถ้า doPost ก็ส่งเข้า Facebook) 1 แถว
 * คืน { kind: done|ready|wait|error, status, postId, note }
 */
function evaluateRow_(row, timeText, ctx, doPost) {
  try {
    const page = pageOfKey_(row[COL.PAGE - 1], ctx.pages);
    const token = tokenOf_(page, ctx.props);
    const ts = toTimestamp_(row[COL.DATE - 1], timeText, ctx.ssTz);
    const caption = String(row[COL.CAPTION - 1]).trim();
    const imageVal = String(row[COL.IMAGE - 1]).trim();
    if (!caption && !imageVal) throw new Error('ไม่มีทั้งแคปชั่นและรูป');
    const image = imageVal ? resolveImage_(imageVal, ctx) : null;

    if (ts < ctx.minSec) throw new Error('เลยเวลาแล้ว (ต้องตั้งล่วงหน้าอย่างน้อย ' + CONFIG.MIN_MINUTES_AHEAD + ' นาที)');
    if (ts > ctx.maxSec) {
      return { kind: 'wait', status: STATUS.WAIT, postId: '',
        note: 'เกิน ' + CONFIG.MAX_DAYS_AHEAD + ' วัน ระบบรายวันจะตั้งเวลาให้เมื่อถึงคิว' };
    }
    if (!doPost) {
      return { kind: 'ready', status: STATUS.READY, postId: '',
        note: 'จะโพสต์ ' + formatTs_(ts) + (image ? ' พร้อมรูป ' + image.getName() : ' (ไม่มีรูป)') };
    }
    const postId = publishScheduled_(page.id, token, caption, image, ts);
    return { kind: 'done', status: STATUS.DONE, postId: String(postId), note: 'จะขึ้นเพจ ' + formatTs_(ts) };
  } catch (e) {
    return { kind: 'error', status: STATUS.ERROR, postId: '', note: e.message };
  }
}

function pageOfKey_(rawKey, pages) {
  const page = pages[String(rawKey).trim().toLowerCase()];
  if (!page) throw new Error('ไม่รู้จักเพจ "' + rawKey + '" (ต้องตรงกับรหัสเพจในชีต Pages)');
  return page;
}

function tokenOf_(page, props) {
  const token = props.getProperty('PAGE_TOKEN_' + page.id);
  if (!token) throw new Error('ยังไม่มี token ของเพจนี้ (ทำขั้น "เชื่อมเพจ Facebook" ใหม่)');
  return token;
}

/** ส่งโพสต์แบบตั้งเวลาเข้า Facebook คืนค่า post id */
function publishScheduled_(pageId, token, caption, imageFile, ts) {
  if (imageFile) {
    const res = graphPost_(pageId + '/photos', {
      source: imageFile.getBlob(),
      caption: caption,
      published: 'false',
      scheduled_publish_time: String(ts),
      access_token: token,
    });
    return res.post_id || res.id;
  }
  const res = graphPost_(pageId + '/feed', {
    message: caption,
    published: 'false',
    scheduled_publish_time: String(ts),
    access_token: token,
  });
  return res.id;
}

// ---------------------------------------------------------------- ระบบอัตโนมัติ

/** รันทุกวันตอน 06:00 เพื่อตั้งเวลาแถวที่เพิ่งเข้าช่วง 29 วัน หรือแถวที่เพิ่มมาใหม่ */
function installDailyTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'schedulePosts') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('schedulePosts').timeBased().everyDays(1).atHour(6).inTimezone(CONFIG.TZ).create();
  notify_('เปิดแล้ว: ระบบจะตั้งเวลาโพสต์ที่พร้อมทุกวันตอน 06:00');
}

function scheduleContinuation_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'continueSchedule') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('continueSchedule').timeBased().after(60 * 1000).create();
}

function continueSchedule() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'continueSchedule') ScriptApp.deleteTrigger(t);
  });
  schedulePosts();
}

// ---------------------------------------------------------------- ตัวช่วย

function readPages_() {
  const sheet = getSheet_(CONFIG.SHEET_PAGES);
  const last = sheet.getLastRow();
  const map = {};
  if (last < 2) return map;
  sheet.getRange(2, 1, last - 1, 3).getDisplayValues().forEach(function (r) {
    const key = String(r[0]).trim().toLowerCase();
    if (key && r[2]) map[key] = { key: r[0], name: r[1], id: String(r[2]).trim() };
  });
  return map;
}

/**
 * โฟลเดอร์รูปทั้งหมดจาก IMAGE_FOLDER_ID
 * ใส่ได้หลายโฟลเดอร์ คั่นด้วย , (ลิงก์หรือ ID ก็ได้) ระบบจะค้นโฟลเดอร์ย่อยทุกชั้นด้วย
 */
function getImageFolders_() {
  const raw = PropertiesService.getScriptProperties().getProperty('IMAGE_FOLDER_ID') || '';
  return raw.split(/[\s,]+/).filter(String).map(function (part) {
    const m = part.match(/folders\/([\w-]+)/);
    return DriveApp.getFolderById(m ? m[1] : part);
  });
}

/** โฟลเดอร์หลัก (ตัวแรก) ใช้เก็บรูปที่อัปโหลดจากแอป */
function getImageFolder_() {
  return getImageFolders_()[0] || null;
}

/**
 * ชื่อไฟล์ -> file id ของรูปทุกไฟล์ในโฟลเดอร์รูปและโฟลเดอร์ย่อยทุกชั้น
 * ถ้าชื่อซ้ำกันหลายที่ ใช้ไฟล์ที่แก้ไขล่าสุด
 */
function buildImageIndex_() {
  const index = {};
  const updated = {};
  const seen = {};
  const queue = getImageFolders_();
  while (queue.length) {
    const folder = queue.shift();
    const fid = folder.getId();
    if (seen[fid]) continue;
    seen[fid] = true;
    const files = folder.getFiles();
    while (files.hasNext()) {
      const f = files.next();
      const name = f.getName();
      const t = f.getLastUpdated().getTime();
      if (!(name in index) || t > updated[name]) { index[name] = f.getId(); updated[name] = t; }
    }
    const subs = folder.getFolders();
    while (subs.hasNext()) queue.push(subs.next());
  }
  return index;
}

/** รับชื่อไฟล์ในโฟลเดอร์รูป (รวมโฟลเดอร์ย่อย), ลิงก์ Drive หรือ File ID */
function resolveImage_(val, ctx) {
  const m = val.match(/\/d\/([\w-]{20,})/) || val.match(/[?&]id=([\w-]{20,})/);
  if (m) return DriveApp.getFileById(m[1]);
  if (/^[\w-]{25,}$/.test(val)) {
    try { return DriveApp.getFileById(val); } catch (e) { /* ไม่ใช่ ID ลองหาตามชื่อต่อ */ }
  }
  if (!ctx.index) ctx.index = buildImageIndex_(); // สร้างครั้งเดียวต่อรอบ
  if (ctx.index[val]) return DriveApp.getFileById(ctx.index[val]);
  if (!PropertiesService.getScriptProperties().getProperty('IMAGE_FOLDER_ID')) {
    throw new Error('ยังไม่ได้ใส่ IMAGE_FOLDER_ID ใน Script Properties จึงหารูป "' + val + '" ไม่ได้');
  }
  throw new Error('ไม่พบรูป "' + val + '" ในโฟลเดอร์รูป (ค้นรวมโฟลเดอร์ย่อยแล้ว)');
}

/** วันที่ + เวลา (เวลาไทย) -> unix seconds */
function toTimestamp_(dateVal, timeText, ssTz) {
  const iso = toYmd_(dateVal, ssTz) + 'T' + normTime_(timeText) + ':00' + CONFIG.TZ_OFFSET;
  const ms = Date.parse(iso);
  if (isNaN(ms)) throw new Error('วันที่/เวลาไม่ถูกต้อง: ' + iso);
  return Math.floor(ms / 1000);
}

/** ค่าวันที่จากชีต (Date หรือข้อความ) -> 'yyyy-MM-dd' */
function toYmd_(dateVal, ssTz) {
  if (dateVal instanceof Date) return Utilities.formatDate(dateVal, ssTz, 'yyyy-MM-dd');
  const s = String(dateVal).trim();
  let m;
  if ((m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/))) {
    return fixYear_(+m[1]) + '-' + pad_(+m[2]) + '-' + pad_(+m[3]);
  }
  if ((m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/))) { // วัน/เดือน/ปี
    return fixYear_(+m[3]) + '-' + pad_(+m[2]) + '-' + pad_(+m[1]);
  }
  throw new Error('อ่านวันที่ไม่ได้: "' + s + '" (ใช้ 2026-12-05 หรือ 5/12/2026)');
}

/** '8:00', '08.00', '17:00' -> 'HH:mm' */
function normTime_(timeText) {
  const t = String(timeText).trim().match(/^(\d{1,2})[:.](\d{2})/);
  if (!t || +t[1] > 23 || +t[2] > 59) throw new Error('อ่านเวลาไม่ได้: "' + timeText + '" (ใช้ 08:00 หรือ 17:00)');
  return pad_(+t[1]) + ':' + t[2];
}

function fixYear_(y) { return y > 2400 ? y - 543 : y; } // รองรับปี พ.ศ.

function formatTs_(ts) {
  return Utilities.formatDate(new Date(ts * 1000), CONFIG.TZ, 'd MMM yyyy HH:mm');
}

function pad_(n) { return (n < 10 ? '0' : '') + n; }

function getSheet_(name) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sheet) throw new Error('ไม่พบชีต "' + name + '" (กดเมนู "1) สร้างชีตเริ่มต้น" ก่อน)');
  return sheet;
}

function graphGet_(path, params) {
  const qs = Object.keys(params).map(function (k) {
    return encodeURIComponent(k) + '=' + encodeURIComponent(params[k]);
  }).join('&');
  const res = UrlFetchApp.fetch(graphUrl_(path) + '?' + qs, { muteHttpExceptions: true });
  return parseGraph_(res);
}

function graphPost_(path, payload) {
  const res = UrlFetchApp.fetch(graphUrl_(path), { method: 'post', payload: payload, muteHttpExceptions: true });
  return parseGraph_(res);
}

function graphDelete_(path, token) {
  const res = UrlFetchApp.fetch(graphUrl_(path) + '?access_token=' + encodeURIComponent(token),
    { method: 'delete', muteHttpExceptions: true });
  return parseGraph_(res);
}

function graphUrl_(path) {
  return 'https://graph.facebook.com/' + CONFIG.GRAPH_VERSION + '/' + path;
}

function parseGraph_(res) {
  let body;
  try { body = JSON.parse(res.getContentText()); } catch (e) { body = {}; }
  if (res.getResponseCode() >= 400 || body.error) {
    const err = body.error || {};
    throw new Error('Facebook: ' + (err.message || ('HTTP ' + res.getResponseCode())) + (err.code ? ' (code ' + err.code + ')' : ''));
  }
  return body;
}

/** แสดงข้อความ (ถ้ารันจาก trigger จะไม่มีหน้าจอ ก็แค่ log) */
function notify_(msg) {
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { /* รันจาก trigger */ }
}

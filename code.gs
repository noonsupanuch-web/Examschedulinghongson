/**
 * ============================================================================
 * ระบบจัดตารางสอบออนไลน์ — Backend Google Apps Script (Code.gs)
 * รองรับการเข้าใช้งานพร้อมกันหลายเครื่องจำนวนมาก (High-Concurrency Edition)
 * - ใช้ LockService ป้องกันข้อมูลทับกันเมื่อครูหลายคนกดบันทึกพร้อมกัน
 * - ใช้ CacheService (แบบแบ่งก้อน Chunk) เร่งความเร็วการอ่านข้อมูลและลดโควตา Google Sheets
 * - รองรับชีต Users, Subjects (ในตาราง/นอกตาราง + รายละเอียดการสอบ), Settings, Archives
 * ============================================================================
 */

const SHEET_NAMES = {
  USERS: 'Users',
  SUBJECTS: 'Subjects',
  SETTINGS: 'Settings',
  ARCHIVES: 'Archives'
};

const CACHE_PREFIX = 'EXAM_SCHED_V5_';
const CACHE_TTL_SEC = 120; // แคชข้อมูลอ่านเร็ว 120 วินาที รองรับการเปิดพร้อมกันหลายร้อยเครื่อง (ล้างแคชทันทีเมื่อมีการแก้ไข)
const CACHE_CHUNK_SIZE = 80000; // แบ่งก้อนไม่เกิน 80KB ต่อคีย์ (ขีดจำกัด GAS คือ 100KB)
const LOCK_WAIT_MS = 30000; // รอคิวบันทึกสูงสุด 30 วินาทีเมื่อมีการส่งข้อมูลพร้อมกันจำนวนมาก

/**
 * ฟังก์ชันเริ่มต้นสร้างชีตฐานข้อมูล (รันครั้งแรก 1 ครั้ง หรือทำงานอัตโนมัติเมื่อเรียก API)
 */
function setupInitialSheets() {
  return withScriptLock_(function () {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureAllSheets_(ss);
    invalidateDataCache_();
    return { status: 'ok', message: 'สร้างและเตรียมชีตฐานข้อมูลเรียบร้อยแล้ว' };
  });
}

/**
 * HTTP GET Handler
 * - ?action=getData : ส่งออกข้อมูลทั้งหมดแบบ JSON (ดึงจากแคชเร็วมาก รองรับผู้ใช้จำนวนมากพร้อมกัน)
 * - ไม่ระบุ action : แสดงหน้าเว็บ Index.html (กรณีโฮสต์หน้าเว็บไว้ใน Apps Script โดยตรง)
 */
function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : '';
    if (action === 'getData') {
      return jsonOutput_(apiGetAllData());
    }
    if (action === 'ping') {
      return jsonOutput_({ status: 'ok', serverTime: new Date().toISOString() });
    }
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('ระบบจัดตารางสอบออนไลน์')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    return jsonOutput_({ status: 'error', message: String(err && err.message ? err.message : err) });
  }
}

/**
 * HTTP POST Handler (รับคำสั่งบันทึกข้อมูลทุกประเภทแบบมี LockService ป้องกันข้อมูลชนกัน)
 */
function doPost(e) {
  try {
    const rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const payload = JSON.parse(rawBody);
    const action = payload.action || '';

    if (action === 'getData') {
      return jsonOutput_(apiGetAllData());
    }
    if (action === 'addSubject') {
      return jsonOutput_(apiAddOrMergeSubject(payload.subject));
    }
    if (action === 'saveSubjects') {
      return jsonOutput_(apiSaveSubjects(payload.subjects));
    }
    if (action === 'saveUsers') {
      return jsonOutput_(apiSaveUsers(payload.users));
    }
    if (action === 'saveSettings') {
      return jsonOutput_(apiSaveSettings(payload.settings, payload.isSchedulePublished));
    }
    if (action === 'saveArchive') {
      return jsonOutput_(apiSaveArchive(payload.archive));
    }
    if (action === 'deleteArchive') {
      return jsonOutput_(apiDeleteArchive(payload.archiveId));
    }
    if (action === 'saveAll') {
      return jsonOutput_(apiSaveAllData(payload.data));
    }

    return jsonOutput_({ status: 'error', message: 'ไม่พบคำสั่ง action ที่รองรับ: ' + action });
  } catch (err) {
    return jsonOutput_({ status: 'error', message: String(err && err.message ? err.message : err) });
  }
}

// ============================================================================
// PUBLIC API FUNCTIONS (เรียกใช้ได้ทั้งผ่าน HTTP fetch และ google.script.run)
// ============================================================================

/**
 * ดึงข้อมูลทั้งหมด (ใช้ CacheService เพื่อรองรับการเปิดใช้งานพร้อมกันจำนวนมาก)
 */
function apiGetAllData() {
  const cached = getCacheJson_('ALL_DATA');
  if (cached) {
    return { status: 'ok', cached: true, serverTime: new Date().toISOString(), data: cached };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureAllSheets_(ss);

  const users = readUsersSheet_(ss.getSheetByName(SHEET_NAMES.USERS));
  const subjects = readSubjectsSheet_(ss.getSheetByName(SHEET_NAMES.SUBJECTS));
  const settingsPack = readSettingsSheet_(ss.getSheetByName(SHEET_NAMES.SETTINGS));
  const archives = readArchivesSheet_(ss.getSheetByName(SHEET_NAMES.ARCHIVES));

  const data = {
    initialized: settingsPack.initialized || subjects.length > 0,
    isSchedulePublished: settingsPack.isSchedulePublished,
    settings: settingsPack.settings,
    users: users,
    subjects: subjects,
    archives: archives
  };

  putCacheJson_('ALL_DATA', data);
  return { status: 'ok', cached: false, serverTime: new Date().toISOString(), data: data };
}

/**
 * เพิ่มหรือรวมรายวิชาสอบแบบ Atomic (ปลอดภัยเมื่อครูหลายคนกดส่งวิชาพร้อมกัน)
 * หากมีรหัสวิชาเดียวกันในระดับชั้นเดียวกัน จะรวมชื่อครูผู้สอนเข้าด้วยกันโดยอัตโนมัติ
 */
function apiAddOrMergeSubject(newSubject) {
  if (!newSubject || !newSubject.gradeId || !newSubject.code) {
    return { status: 'error', message: 'ข้อมูลรายวิชาไม่ครบถ้วน' };
  }

  return withScriptLock_(function () {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureAllSheets_(ss);
    const sheet = ss.getSheetByName(SHEET_NAMES.SUBJECTS);
    const subjects = readSubjectsSheet_(sheet);

    const normCode = String(newSubject.code || '').trim().toUpperCase();
    const normGrade = String(newSubject.gradeId || '').trim();
    const incomingTeachers = Array.isArray(newSubject.teachers)
      ? newSubject.teachers.slice()
      : (newSubject.teacher ? [newSubject.teacher] : []);
    const isOutside = (newSubject.examMode === 'outside' || newSubject.examMode === 'out_of_schedule');
    const normalizedMode = isOutside ? 'outside' : 'in_schedule';
    const isRoomSpec = Boolean(newSubject.isRoomSpecific || newSubject.specificRoomsOnly);
    const targetRoomsStr = String(newSubject.targetRooms || '').trim();
    const examDetailStr = String(newSubject.examDetail || '').trim();

    const existingIdx = subjects.findIndex(function (s) {
      return String(s.gradeId).trim() === normGrade &&
        String(s.code).trim().toUpperCase() === normCode;
    });

    if (existingIdx >= 0) {
      const target = subjects[existingIdx];
      const mergedTeachers = Array.isArray(target.teachers) ? target.teachers.slice() : [];
      incomingTeachers.forEach(function (inc) {
        const incName = String(inc.name || '').trim();
        const incRooms = String(inc.rooms || '').trim();
        const incDept = String(inc.department || '').trim();
        const incDetail = String(inc.detail || '').trim();
        if (!incName) return;
        const existT = mergedTeachers.find(function (t) {
          return String(t.name || '').trim() === incName;
        });
        if (existT) {
          if (incRooms && String(existT.rooms || '').indexOf(incRooms) === -1) {
            existT.rooms = existT.rooms ? (existT.rooms + ', ' + incRooms) : incRooms;
          }
          if (incDept && !existT.department) {
            existT.department = incDept;
          }
          if (incDetail) {
            existT.detail = incDetail;
          }
        } else {
          mergedTeachers.push({ name: incName, rooms: incRooms, department: incDept, detail: incDetail });
        }
      });
      target.teachers = mergedTeachers;
      if (newSubject.duration) target.duration = Number(newSubject.duration) || target.duration;
      if (newSubject.examMode) target.examMode = normalizedMode;
      if (examDetailStr) {
        if (!target.examDetail) {
          target.examDetail = examDetailStr;
        } else if (String(target.examDetail).indexOf(examDetailStr) === -1) {
          target.examDetail = target.examDetail + ' | ' + examDetailStr;
        }
      }
      if (typeof newSubject.isRoomSpecific === 'boolean' || typeof newSubject.specificRoomsOnly === 'boolean') {
        target.isRoomSpecific = isRoomSpec;
        if (targetRoomsStr) target.targetRooms = targetRoomsStr;
      }
      if (target.examMode === 'outside') {
        target.dayIndex = null;
        target.slotId = null;
      }
      subjects[existingIdx] = target;
    } else {
      const cleanSub = {
        id: newSubject.id || ('sub_' + Date.now() + '_' + Math.floor(Math.random() * 10000)),
        gradeId: normGrade,
        code: String(newSubject.code || '').trim(),
        name: String(newSubject.name || '').trim(),
        duration: Number(newSubject.duration) || 60,
        dayIndex: isOutside ? null : (newSubject.dayIndex !== undefined ? newSubject.dayIndex : null),
        slotId: isOutside ? null : (newSubject.slotId !== undefined ? newSubject.slotId : null),
        teachers: incomingTeachers.map(function (t) {
          return {
            name: String(t.name || '').trim(),
            rooms: String(t.rooms || '').trim(),
            department: String(t.department || '').trim(),
            detail: String(t.detail || examDetailStr || '').trim()
          };
        }),
        isRoomSpecific: isRoomSpec,
        targetRooms: targetRoomsStr,
        examMode: normalizedMode,
        examDetail: examDetailStr
      };
      subjects.push(cleanSub);
    }

    writeSubjectsSheet_(sheet, subjects);
    markInitialized_(ss.getSheetByName(SHEET_NAMES.SETTINGS));
    SpreadsheetApp.flush();
    invalidateDataCache_();

    return { status: 'ok', data: { subjects: subjects } };
  });
}

/**
 * บันทึกรายวิชาสอบทั้งหมด
 */
function apiSaveSubjects(subjects) {
  if (!Array.isArray(subjects)) {
    return { status: 'error', message: 'ข้อมูลรายวิชาไม่ถูกต้อง' };
  }
  return withScriptLock_(function () {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureAllSheets_(ss);
    writeSubjectsSheet_(ss.getSheetByName(SHEET_NAMES.SUBJECTS), subjects);
    markInitialized_(ss.getSheetByName(SHEET_NAMES.SETTINGS));
    SpreadsheetApp.flush();
    invalidateDataCache_();
    return { status: 'ok' };
  });
}

/**
 * บันทึกรายชื่อและรหัสผ่านผู้ใช้ทั้งหมด
 */
function apiSaveUsers(users) {
  if (!Array.isArray(users)) {
    return { status: 'error', message: 'ข้อมูลผู้ใช้ไม่ถูกต้อง' };
  }
  return withScriptLock_(function () {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureAllSheets_(ss);
    writeUsersSheet_(ss.getSheetByName(SHEET_NAMES.USERS), users);
    SpreadsheetApp.flush();
    invalidateDataCache_();
    return { status: 'ok' };
  });
}

/**
 * บันทึกการตั้งค่าระบบและสถานะการเผยแพร่ตารางสอบ
 */
function apiSaveSettings(settings, isSchedulePublished) {
  return withScriptLock_(function () {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureAllSheets_(ss);
    writeSettingsSheet_(ss.getSheetByName(SHEET_NAMES.SETTINGS), settings, isSchedulePublished, true);
    SpreadsheetApp.flush();
    invalidateDataCache_();
    return { status: 'ok' };
  });
}

/**
 * บันทึกข้อมูลโฟลเดอร์สำรองของแต่ละเทอม (Archives)
 */
function apiSaveArchive(archiveObj) {
  if (!archiveObj || !archiveObj.id) {
    return { status: 'error', message: 'ข้อมูลคลังสำรองไม่ครบถ้วน' };
  }
  return withScriptLock_(function () {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureAllSheets_(ss);
    const sheet = ss.getSheetByName(SHEET_NAMES.ARCHIVES);
    const archives = readArchivesSheet_(sheet);
    const idx = archives.findIndex(function (a) { return a.id === archiveObj.id; });
    if (idx >= 0) {
      archives[idx] = archiveObj;
    } else {
      archives.unshift(archiveObj);
    }
    writeArchivesSheet_(sheet, archives);
    SpreadsheetApp.flush();
    invalidateDataCache_();
    return { status: 'ok', archive: archiveObj };
  });
}

/**
 * ลบข้อมูลโฟลเดอร์สำรองออกจากชีต Archives
 */
function apiDeleteArchive(archiveId) {
  return withScriptLock_(function () {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureAllSheets_(ss);
    const sheet = ss.getSheetByName(SHEET_NAMES.ARCHIVES);
    const archives = readArchivesSheet_(sheet).filter(function (a) { return a.id !== archiveId; });
    writeArchivesSheet_(sheet, archives);
    SpreadsheetApp.flush();
    invalidateDataCache_();
    return { status: 'ok' };
  });
}

/**
 * บันทึกข้อมูลทั้งหมด (Users, Subjects, Settings) พร้อมกันในล็อกเดียว
 */
function apiSaveAllData(data) {
  if (!data || typeof data !== 'object') {
    return { status: 'error', message: 'ข้อมูลสำหรับบันทึกไม่ถูกต้อง' };
  }
  return withScriptLock_(function () {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureAllSheets_(ss);
    if (Array.isArray(data.users) && data.users.length > 0) {
      writeUsersSheet_(ss.getSheetByName(SHEET_NAMES.USERS), data.users);
    }
    if (Array.isArray(data.subjects)) {
      writeSubjectsSheet_(ss.getSheetByName(SHEET_NAMES.SUBJECTS), data.subjects);
    }
    if (data.settings && typeof data.settings === 'object') {
      writeSettingsSheet_(ss.getSheetByName(SHEET_NAMES.SETTINGS), data.settings, data.isSchedulePublished, true);
    }
    SpreadsheetApp.flush();
    invalidateDataCache_();
    return { status: 'ok' };
  });
}

// ============================================================================
// CONCURRENCY LOCK & CHUNKED CACHE HELPERS
// ============================================================================

function withScriptLock_(callback) {
  const lock = LockService.getScriptLock();
  let acquired = false;
  for (let attempt = 0; attempt < 3; attempt++) {
    if (lock.tryLock(Math.floor(LOCK_WAIT_MS / 3))) {
      acquired = true;
      break;
    }
    Utilities.sleep(150 + Math.floor(Math.random() * 350));
  }
  if (!acquired) {
    return {
      status: 'busy',
      retryable: true,
      message: 'ระบบมีผู้ใช้งานบันทึกข้อมูลพร้อมกันจำนวนมาก กำลังจัดคิวลองส่งใหม่ให้อัตโนมัติ...'
    };
  }
  try {
    return callback();
  } finally {
    lock.releaseLock();
  }
}

function putCacheJson_(keyName, obj) {
  try {
    const cache = CacheService.getScriptCache();
    const str = JSON.stringify(obj);
    const totalChunks = Math.ceil(str.length / CACHE_CHUNK_SIZE);
    if (totalChunks > 12) return; // ป้องกันขนาดใหญ่เกินโควตาแคช
    const batch = {};
    batch[CACHE_PREFIX + keyName + '_META'] = String(totalChunks);
    for (let i = 0; i < totalChunks; i++) {
      batch[CACHE_PREFIX + keyName + '_' + i] = str.substr(i * CACHE_CHUNK_SIZE, CACHE_CHUNK_SIZE);
    }
    cache.putAll(batch, CACHE_TTL_SEC);
  } catch (e) {
    // ข้ามหากแคชเต็ม ระบบจะอ่านจากชีตโดยตรงได้ตามปกติ
  }
}

function getCacheJson_(keyName) {
  try {
    const cache = CacheService.getScriptCache();
    const meta = cache.get(CACHE_PREFIX + keyName + '_META');
    if (!meta) return null;
    const totalChunks = parseInt(meta, 10);
    if (!totalChunks || totalChunks < 1) return null;
    const keys = [];
    for (let i = 0; i < totalChunks; i++) {
      keys.push(CACHE_PREFIX + keyName + '_' + i);
    }
    const map = cache.getAll(keys);
    let combined = '';
    for (let i = 0; i < totalChunks; i++) {
      const part = map[CACHE_PREFIX + keyName + '_' + i];
      if (part === undefined || part === null) return null;
      combined += part;
    }
    return JSON.parse(combined);
  } catch (e) {
    return null;
  }
}

function invalidateDataCache_() {
  try {
    const cache = CacheService.getScriptCache();
    const keys = [CACHE_PREFIX + 'ALL_DATA_META'];
    for (let i = 0; i < 12; i++) {
      keys.push(CACHE_PREFIX + 'ALL_DATA_' + i);
    }
    cache.removeAll(keys);
  } catch (e) {}
}

function jsonOutput_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ============================================================================
// SHEET INITIALIZATION & READ/WRITE HELPERS
// ============================================================================

function ensureAllSheets_(ss) {
  // 1. Users Sheet
  let usersSheet = ss.getSheetByName(SHEET_NAMES.USERS);
  if (!usersSheet) {
    usersSheet = ss.insertSheet(SHEET_NAMES.USERS);
    usersSheet.appendRow(['username', 'password', 'name', 'department', 'role']);
    // ตรวจสอบชีตแรกเผื่อมีรายชื่อครูเดิมอยู่แล้ว
    const firstSheet = ss.getSheets()[0];
    const imported = [];
    if (firstSheet && firstSheet.getName() !== SHEET_NAMES.USERS) {
      const vals = firstSheet.getDataRange().getValues();
      if (vals.length > 1) {
        const hdr = vals[0].map(function (c) { return String(c).toLowerCase().trim(); });
        const uIdx = hdr.findIndex(function (h) { return h.indexOf('user') !== -1 || h.indexOf('รหัสผู้ใช้') !== -1; });
        const pIdx = hdr.findIndex(function (h) { return h.indexOf('pass') !== -1 || h.indexOf('รหัสผ่าน') !== -1; });
        const nIdx = hdr.findIndex(function (h) { return h.indexOf('name') !== -1 || h.indexOf('ชื่อ') !== -1; });
        const dIdx = hdr.findIndex(function (h) { return h.indexOf('dept') !== -1 || h.indexOf('กลุ่มสาระ') !== -1; });
        const rIdx = hdr.findIndex(function (h) { return h.indexOf('role') !== -1 || h.indexOf('สิทธิ์') !== -1; });
        if (uIdx >= 0 && pIdx >= 0) {
          for (let i = 1; i < vals.length; i++) {
            const u = String(vals[i][uIdx] || '').trim();
            const p = String(vals[i][pIdx] || '').trim();
            if (!u || !p) continue;
            imported.push([
              u,
              p,
              nIdx >= 0 ? String(vals[i][nIdx] || u).trim() : u,
              dIdx >= 0 ? String(vals[i][dIdx] || 'ไม่ระบุกลุ่มสาระ').trim() : 'ไม่ระบุกลุ่มสาระ',
              rIdx >= 0 ? (String(vals[i][rIdx] || '').toLowerCase().indexOf('admin') !== -1 ? 'admin' : 'teacher') : 'teacher'
            ]);
          }
        }
      }
    }
    const hasAdmin = imported.some(function (row) { return String(row[0]).toLowerCase() === 'krunoon'; });
    if (!hasAdmin) {
      imported.unshift(['krunoon', 'krunoonadmin', 'ผู้ดูแลระบบ (ครูหนุน)', 'ฝ่ายวิชาการ / วัดผล', 'admin']);
    }
    if (imported.length > 0) {
      usersSheet.getRange(2, 1, imported.length, 5).setValues(imported);
    }
  }

  // 2. Subjects Sheet
  let subSheet = ss.getSheetByName(SHEET_NAMES.SUBJECTS);
  if (!subSheet) {
    subSheet = ss.insertSheet(SHEET_NAMES.SUBJECTS);
    subSheet.appendRow(['id', 'gradeId', 'code', 'name', 'duration', 'dayIndex', 'slotId', 'teachersJson', 'isRoomSpecific', 'examMode', 'targetRooms', 'examDetail']);
  }

  // 3. Settings Sheet
  let setSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  if (!setSheet) {
    setSheet = ss.insertSheet(SHEET_NAMES.SETTINGS);
    setSheet.appendRow(['key', 'value']);
    setSheet.appendRow(['initialized', 'false']);
    setSheet.appendRow(['isSchedulePublished', 'true']);
  }

  // 4. Archives Sheet
  let arcSheet = ss.getSheetByName(SHEET_NAMES.ARCHIVES);
  if (!arcSheet) {
    arcSheet = ss.insertSheet(SHEET_NAMES.ARCHIVES);
    arcSheet.appendRow(['id', 'label', 'archivedAt', 'snapshotChunk1', 'snapshotChunk2', 'snapshotChunk3', 'snapshotChunk4']);
  }
}

function readUsersSheet_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const colCount = Math.max(5, sheet.getLastColumn());
  const rows = sheet.getRange(2, 1, lastRow - 1, colCount).getValues();
  const list = [];
  rows.forEach(function (r, idx) {
    const username = String(r[0] || '').trim();
    const password = String(r[1] || '').trim();
    if (!username) return;
    const savedId = colCount >= 6 ? String(r[5] || '').trim() : '';
    list.push({
      id: savedId || ('u_' + username.toLowerCase().replace(/[^a-z0-9_]/g, '') + '_' + idx),
      username: username,
      password: password,
      name: String(r[2] || username).trim(),
      department: String(r[3] || 'ไม่ระบุกลุ่มสาระ').trim(),
      role: String(r[4] || 'teacher').trim().toLowerCase() === 'admin' ? 'admin' : 'teacher'
    });
  });
  return list;
}

function writeUsersSheet_(sheet, users) {
  clearDataRows_(sheet);
  if (sheet.getLastColumn() < 6) {
    sheet.getRange(1, 1, 1, 6).setValues([['username', 'password', 'name', 'department', 'role', 'id']]);
  }
  if (!users || users.length === 0) return;
  const values = users.map(function (u, idx) {
    return [
      String(u.username || '').trim(),
      String(u.password || '').trim(),
      String(u.name || '').trim(),
      String(u.department || 'ไม่ระบุกลุ่มสาระ').trim(),
      u.role === 'admin' ? 'admin' : 'teacher',
      String(u.id || ('u_' + idx))
    ];
  });
  sheet.getRange(2, 1, values.length, 6).setValues(values);
}

function readSubjectsSheet_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const colCount = Math.max(12, sheet.getLastColumn());
  const rows = sheet.getRange(2, 1, lastRow - 1, colCount).getValues();
  const list = [];
  rows.forEach(function (r) {
    const id = String(r[0] || '').trim();
    const gradeId = String(r[1] || '').trim();
    const code = String(r[2] || '').trim();
    if (!gradeId || !code) return;
    let teachers = [];
    try {
      teachers = JSON.parse(String(r[7] || '[]'));
    } catch (e) {
      try {
        teachers = JSON.parse(String(r[8] || '[]'));
      } catch (e2) {
        teachers = [];
      }
    }
    const rawDay = r[5];
    const dayIndex = (rawDay === '' || rawDay === null || rawDay === undefined) ? null : Number(rawDay);
    const slotId = (r[6] === '' || r[6] === null || r[6] === undefined) ? null : String(r[6]);
    const isRoomSpecific = String(r[8] || '').toLowerCase() === 'true' || r[8] === true;
    const rawMode = String(r[9] || '').trim();
    const examMode = (rawMode === 'outside' || rawMode === 'out_of_schedule') ? 'outside' : 'in_schedule';
    const targetRooms = colCount >= 11 ? String(r[10] || '').trim() : '';
    const examDetail = colCount >= 12 ? String(r[11] || '').trim() : '';

    list.push({
      id: id || ('sub_' + list.length),
      gradeId: gradeId,
      code: code,
      name: String(r[3] || '').trim(),
      duration: Number(r[4]) || 60,
      dayIndex: isNaN(dayIndex) ? null : dayIndex,
      slotId: slotId,
      teachers: Array.isArray(teachers) ? teachers : [],
      isRoomSpecific: isRoomSpecific,
      targetRooms: targetRooms,
      examMode: examMode,
      examDetail: examDetail
    });
  });
  return list;
}

function writeSubjectsSheet_(sheet, subjects) {
  clearDataRows_(sheet);
  if (sheet.getLastColumn() < 12) {
    sheet.getRange(1, 1, 1, 12).setValues([['id', 'gradeId', 'code', 'name', 'duration', 'dayIndex', 'slotId', 'teachersJson', 'isRoomSpecific', 'examMode', 'targetRooms', 'examDetail']]);
  }
  if (!subjects || subjects.length === 0) return;
  const values = subjects.map(function (s) {
    const isOut = (s.examMode === 'outside' || s.examMode === 'out_of_schedule');
    return [
      String(s.id || ''),
      String(s.gradeId || ''),
      String(s.code || ''),
      String(s.name || ''),
      Number(s.duration) || 60,
      (isOut || s.dayIndex === null || s.dayIndex === undefined) ? '' : Number(s.dayIndex),
      (isOut || s.slotId === null || s.slotId === undefined) ? '' : String(s.slotId),
      JSON.stringify(Array.isArray(s.teachers) ? s.teachers : []),
      Boolean(s.isRoomSpecific || s.specificRoomsOnly),
      isOut ? 'outside' : 'in_schedule',
      String(s.targetRooms || ''),
      String(s.examDetail || '')
    ];
  });
  sheet.getRange(2, 1, values.length, 12).setValues(values);
}

function readSettingsSheet_(sheet) {
  const lastRow = sheet.getLastRow();
  const kv = {};
  if (lastRow > 1) {
    const rows = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
    rows.forEach(function (r) {
      const k = String(r[0] || '').trim();
      if (k) kv[k] = String(r[1] || '');
    });
  }
  let settings = null;
  if (kv.settingsJson) {
    try {
      settings = JSON.parse(kv.settingsJson);
    } catch (e) {
      settings = null;
    }
  } else if (kv.settingsChunkCount) {
    const cnt = parseInt(kv.settingsChunkCount, 10) || 0;
    let combined = '';
    for (let i = 0; i < cnt; i++) {
      combined += (kv['settingsChunk_' + i] || '');
    }
    try {
      settings = JSON.parse(combined);
    } catch (e) {
      settings = null;
    }
  }
  return {
    initialized: kv.initialized === 'true',
    isSchedulePublished: kv.isSchedulePublished === undefined ? true : kv.isSchedulePublished === 'true',
    settings: settings
  };
}

function writeSettingsSheet_(sheet, settings, isSchedulePublished, initialized) {
  clearDataRows_(sheet);
  const rows = [
    ['initialized', initialized ? 'true' : 'false'],
    ['isSchedulePublished', isSchedulePublished === false ? 'false' : 'true']
  ];
  if (settings && typeof settings === 'object') {
    const jsonStr = JSON.stringify(settings);
    const maxCell = 45000; // ป้องกันเกินขีดจำกัด 50,000 ตัวอักษรต่อเซลล์ (กรณีมีโลโก้ขนาดใหญ่)
    if (jsonStr.length <= maxCell) {
      rows.push(['settingsJson', jsonStr]);
    } else {
      const chunks = Math.ceil(jsonStr.length / maxCell);
      rows.push(['settingsChunkCount', String(chunks)]);
      for (let i = 0; i < chunks; i++) {
        rows.push(['settingsChunk_' + i, jsonStr.substr(i * maxCell, maxCell)]);
      }
    }
  }
  sheet.getRange(2, 1, rows.length, 2).setValues(rows);
}

function markInitialized_(sheet) {
  const pack = readSettingsSheet_(sheet);
  if (!pack.initialized) {
    writeSettingsSheet_(sheet, pack.settings, pack.isSchedulePublished, true);
  }
}

function readArchivesSheet_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const colCount = Math.max(7, sheet.getLastColumn());
  const rows = sheet.getRange(2, 1, lastRow - 1, colCount).getValues();
  const list = [];
  rows.forEach(function (r) {
    const id = String(r[0] || '').trim();
    if (!id) return;
    let rawJson = '';
    for (let c = 3; c < colCount; c++) {
      rawJson += String(r[c] || '');
    }
    try {
      const parsed = JSON.parse(rawJson);
      list.push(parsed);
    } catch (e) {
      // ข้ามข้อมูลที่ไม่สมบูรณ์
    }
  });
  return list;
}

function writeArchivesSheet_(sheet, archives) {
  clearDataRows_(sheet);
  if (!archives || archives.length === 0) return;
  const maxCell = 45000;
  const rows = archives.map(function (arc) {
    const jsonStr = JSON.stringify(arc);
    return [
      String(arc.id || ''),
      String(arc.folderName || arc.label || ''),
      String(arc.archivedAt || ''),
      jsonStr.substr(0, maxCell),
      jsonStr.substr(maxCell, maxCell),
      jsonStr.substr(maxCell * 2, maxCell),
      jsonStr.substr(maxCell * 3, maxCell)
    ];
  });
  sheet.getRange(2, 1, rows.length, 7).setValues(rows);
}

function clearDataRows_(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow > 1 && lastCol > 0) {
    sheet.getRange(2, 1, lastRow - 1, lastCol).clearContent();
  }
}
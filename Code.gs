/** Repair Management System — Apps Script entry point and shared utilities. */
const APP = Object.freeze({
  name: 'Repair Desk',
  version: '1.0.0',
  sheets: { users: 'Users', repairs: 'Repairs', categories: 'Categories', branches: 'Branches', sessions: 'Sessions', counters: 'Counters', assets: 'Assets', assetTypes: 'AssetTypes', checkTypes: 'CheckTypes', plans: 'MaintenancePlans', inspections: 'Inspections' },
  roles: ['Admin', 'User', 'Officer', 'Technician', 'Director'],
  statuses: ['รอรับงาน', 'กำลังซ่อม', 'เสร็จสิ้น', 'ยกเลิก'],
  initialCategories: [
    ['ไฟฟ้า', '#F59E0B', 'fa-bolt', true], ['ประปา', '#06B6D4', 'fa-faucet', true],
    ['อาคาร/สถานที่', '#8B5CF6', 'fa-building', true], ['คอมพิวเตอร์', '#3B82F6', 'fa-computer', true],
    ['ครุภัณฑ์', '#10B981', 'fa-chair', true], ['อื่น ๆ', '#64748B', 'fa-screwdriver-wrench', true]
  ]
});

function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle(APP.name + ' | ระบบแจ้งซ่อม')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

function include(filename) { return HtmlService.createHtmlOutputFromFile(filename).getContent(); }

function authorizeEmailNotifications_() {
  const remaining=MailApp.getRemainingDailyQuota();
  console.log('Email notification authorization complete. Remaining daily recipients: '+remaining);
  return remaining;
}

// The editor's Run menu hides names ending in "_". This stays safe as a web endpoint because every setup_ step only
// adds what is missing, and the result (links, a first admin password) goes to the owner's execution log, not the caller.
function setup() { setup_(); }

/** Every sheet the code uses, by APP.sheets key, with the columns it reads or writes. setup_ adds what is missing. */
function schema_() {
  return [
    ['users', ['userId','username','passwordHash','salt','fullName','email','role','department','branch','position','active','createdAt']],
    ['repairs', ['repairId','ticketNo','createdAt','updatedAt','reporterId','reporterName','title','categoryId','categoryName','branch','location','details','urgency','status','estimate','approvedAmount','assigneeId','assigneeName','filesJson','historyJson','cancelledAt','assetId','assetLabel','afterFilesJson']],
    ['categories', ['categoryId','name','color','icon','active','createdAt']],
    ['branches', ['branchId','name','active','createdAt']],
    ['sessions', ['tokenHash','userId','expiresAt']],
    ['counters', ['year','lastNumber']],
    ['assets', ['assetId',...ASSET_FIELDS,'assetStatus','createdAt','updatedAt']],
    ['assetTypes', ['typeId','name','active','createdAt']],
    ['checkTypes', ['checkTypeId','name','itemsJson','active','createdAt']],
    ['plans', ['planId','assetId','checkTypeId','assigneeId','unit','every','startDate','note','active','createdAt','updatedAt']],
    ['inspections', ['inspectionId','planId','dueDate','assetId','checkTypeId','result','itemsJson','note','inspectedBy','inspectedByName','inspectedAt','repairId','repairTicketNo']]
  ];
}
const SCHEMA_OK_KEY = 'schemaOk';
function missingHeaders_(sh, headers) { const current = sh.getLastColumn() ? sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(String) : []; return headers.filter(h => !current.includes(h)); }
/** Sheets or columns the code expects but the spreadsheet lacks. Writes to a missing column are silently dropped, so
 * Admins see this on the dashboard. A clean result is cached for 6 hours so most loads skip the header reads. */
function schemaProblems_() {
  const cache = CacheService.getScriptCache(); if (cache.get(SCHEMA_OK_KEY)) return [];
  const ss = getSpreadsheet_(), problems = [];
  schema_().forEach(([key, headers]) => { const sh = ss.getSheetByName(APP.sheets[key]); const columns = sh ? missingHeaders_(sh, headers) : headers; if (columns.length) problems.push({ sheet: APP.sheets[key], missingSheet: !sh, columns }); });
  if (!problems.length) cache.put(SCHEMA_OK_KEY, '1', 21600);
  return problems;
}

/** Creates or completes sheets, folders, triggers, and a one-time admin credential. Run `setup` from the editor. */
function setup_() {
  const props = PropertiesService.getScriptProperties();
  let ssId = props.getProperty('SPREADSHEET_ID');
  let ss = ssId ? SpreadsheetApp.openById(ssId) : SpreadsheetApp.create('Repair Management System — Database');
  props.setProperty('SPREADSHEET_ID', ss.getId());
  schema_().forEach(([key, headers]) => {
    const name = APP.sheets[key];
    let sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) { sh.appendRow(headers); sh.setFrozenRows(1); sh.getRange(1,1,1,headers.length).setFontWeight('bold').setBackground('#1E3A8A').setFontColor('#FFFFFF'); }
    else {
      const missing=missingHeaders_(sh, headers);
      if(missing.length){sh.getRange(1,sh.getLastColumn()+1,1,missing.length).setValues([missing]).setFontWeight('bold').setBackground('#1E3A8A').setFontColor('#FFFFFF');}
    }
  });
  migrateLegacyRepairStatuses_();
  const cats = ss.getSheetByName(APP.sheets.categories);
  const types = ss.getSheetByName(APP.sheets.assetTypes);
  const checkTypes = ss.getSheetByName(APP.sheets.checkTypes);
  if (checkTypes.getLastRow() < 2) PM_INITIAL_CHECK_TYPES.forEach(([name, items]) => checkTypes.appendRow([Utilities.getUuid(), name, JSON.stringify(items), true, new Date()]));
  if (types.getLastRow() < 2) ASSET_INITIAL_TYPES.forEach(name => types.appendRow([Utilities.getUuid(), name, true, new Date()]));
  if (cats.getLastRow() < 2) APP.initialCategories.forEach(c => cats.appendRow([Utilities.getUuid(), c[0], c[1], c[2], c[3], new Date()]));
  let folderId = props.getProperty('UPLOAD_FOLDER_ID');
  if (!folderId) { folderId = DriveApp.createFolder('Repair Management System — Attachments').getId(); props.setProperty('UPLOAD_FOLDER_ID', folderId); }
  installDailyTrigger_('cleanupOrphanUploads', 3);
  installDailyTrigger_('notifyOverduePm', 7);
  installDailyTrigger_('backupDatabase', 2);
  const users = ss.getSheetByName(APP.sheets.users);
  let admin = null;
  if (users.getLastRow() < 2) {
    const password = Utilities.getUuid().replace(/-/g,'').slice(0,14) + '!';
    const salt = Utilities.getUuid();
    appendObject_('users',{userId:Utilities.getUuid(),username:'admin',passwordHash:passwordHash_(password,salt),salt,fullName:'ผู้ดูแลระบบ',role:'Admin',department:'งานสารสนเทศ',branch:'',position:'ผู้ดูแลระบบ',active:true,createdAt:new Date()});
    admin = { username: 'admin', password: password };
  }
  const result = { spreadsheetUrl: ss.getUrl(), uploadFolderUrl: 'https://drive.google.com/drive/folders/' + folderId, initialAdmin: admin,
    message: admin ? 'บันทึกรหัสผ่านเริ่มต้นไว้ทันที ระบบจะแสดงอีกครั้งเมื่อยังไม่มีผู้ใช้' : 'สร้างโครงสร้างฐานข้อมูลเรียบร้อยแล้ว' };
  // The Apps Script editor does not reliably display a function's return value; log setup links and the one-time credential.
  console.log(JSON.stringify(result));
  return result;
}

// Each google.script.run call is a fresh execution, so these caches live for one request only.
let spreadsheet_ = null;
const rowsCache_ = {};
const BACKUP_KEEP = 30;
/** Daily trigger handler: copies the database spreadsheet into a Backups folder and trashes copies beyond the newest BACKUP_KEEP. */
function backupDatabase(e) { requireTrigger_(e); return backupSpreadsheet_(); }
function backupSpreadsheet_() {
  const props = PropertiesService.getScriptProperties(), ssId = props.getProperty('SPREADSHEET_ID');
  if (!ssId) return null;
  let folder = null;
  try { const id = props.getProperty('BACKUP_FOLDER_ID'); if (id) folder = DriveApp.getFolderById(id); } catch (err) { folder = null; }
  if (!folder || folder.isTrashed()) { folder = DriveApp.createFolder('Repair Management System — Backups'); props.setProperty('BACKUP_FOLDER_ID', folder.getId()); }
  const copy = DriveApp.getFileById(ssId).makeCopy('Repair DB backup ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HHmm'), folder);
  const files = [], it = folder.getFiles();
  while (it.hasNext()) files.push(it.next());
  files.sort((a, b) => b.getDateCreated() - a.getDateCreated());
  const old = files.slice(BACKUP_KEEP);
  old.forEach(f => f.setTrashed(true));
  console.log('Backup ' + copy.getName() + ' saved; trashed ' + old.length + ' old copies');
  return { backupId: copy.getId(), trashed: old.length };
}

function getSpreadsheet_() {
  if (spreadsheet_) return spreadsheet_;
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('ยังไม่ได้ตั้งค่าฐานข้อมูล กรุณารัน setup จาก Apps Script Editor ก่อน');
  return spreadsheet_ = SpreadsheetApp.openById(id);
}
function sheet_(key) { return getSpreadsheet_().getSheetByName(APP.sheets[key]); }
function migrateLegacyRepairStatuses_() {
  const sh=sheet_('repairs'), values=sh.getDataRange().getValues();
  if(values.length<2)return;
  const statusCol=values[0].indexOf('status');if(statusCol<0)return;
  for(let i=1;i<values.length;i++)if(['รอประเมิน','รออนุมัติ'].includes(String(values[i][statusCol])))sh.getRange(i+1,statusCol+1).setValue('รอรับงาน');
  markWritten_('repairs');
}
function rows_(key) {
  if (!rowsCache_[key]) {
    const sh = sheet_(key);
    if (!sh) throw new Error('ไม่พบแท็บ ' + APP.sheets[key] + ' กรุณารัน setup จาก Apps Script Editor อีกครั้ง');
    const values = sh.getDataRange().getValues(), headers = values.shift() || [];
    rowsCache_[key] = values.map(row => Object.fromEntries(headers.map((h,i) => [h, row[i]])));
  }
  return rowsCache_[key].map(o => Object.assign({}, o));
}
/** Reread inside a lock: a cached read taken before the lock may predate another request's write. */
function freshRows_(key) { markWritten_(key); return rows_(key); }
function markWritten_(key) { delete rowsCache_[key]; }
// Trigger handlers must be public; checking the id against this project's triggers keeps google.script.run callers out.
function requireTrigger_(e) { if (!e || !e.triggerUid || !ScriptApp.getProjectTriggers().some(t => t.getUniqueId() === e.triggerUid)) throw new Error('ใช้ได้เฉพาะจาก trigger ของระบบ'); }
function installDailyTrigger_(handler, hour) {
  if (ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === handler)) return false;
  ScriptApp.newTrigger(handler).timeBased().everyDays(1).atHour(hour).create(); return true;
}
const LOCK_WAIT_MS = 10000;
// waitLock's own timeout error is English and technical; users only need to know to try again.
function scriptLock_() { const lock = LockService.getScriptLock(); if (!lock.tryLock(LOCK_WAIT_MS)) throw new Error('ระบบกำลังบันทึกรายการอื่นอยู่ กรุณาลองใหม่อีกครั้งในไม่กี่วินาที'); return lock; }
function withScriptLock_(fn) { const lock = scriptLock_(); try { return fn(); } finally { lock.releaseLock(); } }
// Sheets parses typed text: "=..." becomes a live formula, "0123" loses its zero, "2026-01-01" turns into a date. The leading
// apostrophe stores the exact text; Sheets hides it and getValues() returns the text without it.
function toCell_(value) { return typeof value === 'string' && value !== '' ? "'" + value : value; }
function toRow_(headers, obj) { return headers.map(h => obj[h] === undefined ? '' : toCell_(obj[h])); }
function appendObject_(key, obj) {
  const sh = sheet_(key), headers = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];
  sh.appendRow(toRow_(headers, obj));
  markWritten_(key);
  return sh.getLastRow();
}
function updateObject_(key, idField, id, patch) {
  const sh = sheet_(key), values = sh.getDataRange().getValues(), headers = values[0], idCol = headers.indexOf(idField);
  for (let i=1;i<values.length;i++) if (String(values[i][idCol]) === String(id)) {
    Object.keys(patch).forEach(k => { const c=headers.indexOf(k); if (c >= 0) sh.getRange(i+1,c+1).setValue(toCell_(patch[k])); }); markWritten_(key); return true;
  }
  return false;
}
function deleteObject_(key, idField, id) {
  const sh=sheet_(key), values=sh.getDataRange().getValues(), col=values[0].indexOf(idField);
  for(let i=1;i<values.length;i++) if(String(values[i][col])===String(id)){sh.deleteRow(i+1);markWritten_(key);return true;} return false;
}
/** One SHA-256 pass. Fine for random session tokens; passwords go through passwordHash_. */
function hashToken_(value, salt) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + value, Utilities.Charset.UTF_8));
}
// Stored as v2$rounds$hash so the round count can rise later without breaking existing passwords.
const PASSWORD_ROUNDS = 1000;
function stretch_(password, salt, rounds) {
  const saltBytes = Utilities.newBlob(String(salt)).getBytes();
  let digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + password, Utilities.Charset.UTF_8);
  for (let i = 1; i < rounds; i++) digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, digest.concat(saltBytes));
  return Utilities.base64EncodeWebSafe(digest);
}
function passwordHash_(password, salt) { return 'v2$' + PASSWORD_ROUNDS + '$' + stretch_(password, salt, PASSWORD_ROUNDS); }
/** True when password matches; accepts the old single-pass format so existing accounts keep working until their next login upgrades them. */
function verifyPassword_(password, user) {
  const stored = String(user.passwordHash || ''), parts = stored.split('$');
  if (parts[0] === 'v2' && parts.length === 3) return stretch_(password, String(user.salt), Number(parts[1])) === parts[2];
  return !!stored && hashToken_(password, String(user.salt)) === stored;
}
function publicUser_(u) { return { userId:u.userId, username:u.username, fullName:u.fullName, email:u.email||'', role:u.role, department:u.department, branch:u.branch||'', position:u.position }; }
function jsonSafe_(value) { return JSON.parse(JSON.stringify(value, (_,v) => v instanceof Date ? v.toISOString() : v)); }

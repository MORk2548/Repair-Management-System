// Counts Apps Script service calls made by getCalendarData and getDashboard against a realistically sized fake database.
// Each service call crosses from the script into Google's services, so on Apps Script the count drives the request time.
// Run: node tools/bench-server.js [dir with .gs files] [--sizes]
const fs = require('fs'), vm = require('vm'), crypto = require('crypto'), path = require('path');
const dir = process.argv.slice(2).find(a => !a.startsWith('--')) || path.join(__dirname, '..'), D = 864e5, now = Date.UTC(2026, 10, 19, 5);
const counts = {}, tick = k => { counts[k] = (counts[k] || 0) + 1; };
const sheet = rows => ({ getDataRange: () => (tick('sheet read'), { getValues: () => rows.map(r => r.slice()) }), getLastColumn: () => rows[0].length, getLastRow: () => rows.length });
const ymd = t => new Date(t + 7 * 36e5).toISOString().slice(0, 10), MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const format = (t, f) => { const d = ymd(t); return f === 'yyyy-MM' ? d.slice(0, 7) : f === 'MMM yy' ? MONTHS[Number(d.slice(5, 7)) - 1] + ' ' + d.slice(2, 4) : d; };
const ctx = { console, Date, JSON, String, Number, Error, Object, Set, Map, Math, Array, Intl,
  CacheService: { getScriptCache: () => ({ get: () => null, put() {}, remove() {} }) },
  Utilities: { getUuid: () => crypto.randomUUID(), computeDigest: (_, s) => (tick('Utilities.computeDigest'), [...crypto.createHash('sha256').update(s).digest()]), base64EncodeWebSafe: b => Buffer.from(b).toString('base64url'), DigestAlgorithm: {}, Charset: {},
    formatDate: (d, tz, f) => (tick('Utilities.formatDate'), format(d.getTime(), f)), parseDate: (s) => (tick('Utilities.parseDate'), new Date(s.replace(' ', 'T') + '+07:00')) },
  Session: { getScriptTimeZone: () => (tick('Session.getScriptTimeZone'), 'Asia/Bangkok') },
  PropertiesService: { getScriptProperties: () => ({ getProperty: () => 'X' }) } };
vm.createContext(ctx);
['Code.gs', 'Auth.gs', 'Repairs.gs', 'Assets.gs', 'Maintenance.gs', 'DriveUpload.gs'].forEach(f => vm.runInContext(fs.readFileSync(path.join(dir, f), 'utf8'), ctx));
const H = s => vm.runInContext(s, ctx), schema = Object.fromEntries(H('schema_()'));
const table = (key, n, make) => sheet([schema[key], ...Array.from({ length: n }, (_, i) => { const o = make(i); return schema[key].map(h => o[h] ?? ''); })]);
const token = 'tok', history = JSON.stringify(Array.from({ length: 4 }, (_, i) => ({ at: new Date(now - i * D), by: 'ช่างเอ', status: 'กำลังซ่อม', note: 'ตรวจสอบและเปลี่ยนอะไหล่ตามที่แจ้ง' })));
const sheets = {
  Users: table('users', 60, i => ({ userId: 'u' + i, username: 'u' + i, fullName: 'ผู้ใช้ ' + i, role: i ? 'Technician' : 'Admin', active: true })),
  Sessions: table('sessions', 1, () => ({ tokenHash: 'tok', userId: 'u0', expiresAt: new Date(Date.now() + D) })),
  Repairs: table('repairs', 3000, i => ({ repairId: 'r' + i, ticketNo: 'RE-' + i, categoryId: 'k' + (i % 6), createdAt: new Date(now - (i % 700) * D - (i % 24) * 36e5), updatedAt: new Date(now - (i % 700) * D), title: 'งานซ่อม ' + i, status: i % 5 ? 'เสร็จสิ้น' : 'รอรับงาน', filesJson: '[]', historyJson: history })),
  Assets: table('assets', 500, i => ({ assetId: 'A' + i, assetName: 'เครื่อง ' + i, warrantyExpire: new Date(now + (i - 250) * 3 * D), assetStatus: 'ACTIVE' })),
  CheckTypes: table('checkTypes', 8, i => ({ checkTypeId: 'c' + i, name: 'ตรวจ ' + i, itemsJson: JSON.stringify(H('PM_INITIAL_CHECK_TYPES')[i % 2][1]), active: true })),
  MaintenancePlans: table('plans', 150, i => ({ planId: 'p' + i, assetId: 'A' + i, checkTypeId: 'c' + (i % 8), assigneeId: 'u' + (i % 60), unit: ['day', 'week', 'month'][i % 3], every: 1 + (i % 3), startDate: new Date(now - 730 * D), active: true })),
  Categories: table('categories', 6, i => ({ categoryId: 'k' + i, name: 'หมวด ' + i, active: true })),
  Inspections: table('inspections', 3000, i => ({ inspectionId: 'i' + i, planId: 'p' + (i % 150), dueDate: new Date(now - (i % 600) * D), result: 'pass', itemsJson: '[]' }))
};
ctx.SpreadsheetApp = { openById: () => (tick('SpreadsheetApp.openById'), { getSheetByName: n => sheets[n] || null }) };
H(`hashToken_ = () => 'tok'`);
const run = (from, to) => { for (const k in counts) delete counts[k]; H('for (const k in rowsCache_) delete rowsCache_[k]; spreadsheet_ = null');
  const t = process.hrtime.bigint(), out = ctx.getCalendarData(token, from, to), ms = Number(process.hrtime.bigint() - t) / 1e6;
  const json = JSON.stringify(out);
  return { range: from + '..' + to, ms: Math.round(ms), payloadKB: Math.round(Buffer.byteLength(json) / 1024), outputSha: crypto.createHash('sha256').update(json).digest('hex').slice(0, 12), events: { repairs: out.repairs.length, pm: out.pm.length, warranties: out.warranties.length }, calls: { ...counts } }; };
console.log(JSON.stringify(run('2026-10-25', '2026-12-05'), null, 1));
for (const k in counts) delete counts[k]; H('for (const k in rowsCache_) delete rowsCache_[k]; spreadsheet_ = null');
const dash = ctx.getDashboard(token);
console.log(JSON.stringify({ getDashboard: { outputSha: crypto.createHash('sha256').update(JSON.stringify(dash)).digest('hex').slice(0, 12), monthly: dash.monthly.map(m => m.label + '=' + m.count).join(' '), calls: { ...counts } } }, null, 1));
if (process.argv.includes('--sizes')) { const out = ctx.getCalendarData(token, '2026-10-25', '2026-12-05'), kb = v => Math.round(Buffer.byteLength(JSON.stringify(v)) / 1024);
  console.log({ repairsKB: kb(out.repairs), pmKB: kb(out.pm), warrantiesKB: kb(out.warranties) }); }

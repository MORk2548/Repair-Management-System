/** Preventive maintenance: check types (checklists) and per-asset plans with a repeating schedule. Dates in plans are whole days, handled as yyyy-MM-dd strings. */
const PM_VIEW_ROLES = ['Admin','Officer','Technician','Director'];
const PM_ASSIGNEE_ROLES = ['Admin','Officer','Technician'];
const PM_UNITS = ['day','week','month'];
const PM_INITIAL_CHECK_TYPES = [
  ['ตรวจเช็คคอมพิวเตอร์ประจำเดือน', ['ทำความสะอาดเครื่องและพัดลม','ตรวจพื้นที่ว่างในดิสก์','อัปเดต Windows','สแกนไวรัส']],
  ['Backup ข้อมูล', ['สำรองข้อมูลสำเร็จ','ทดสอบเปิดไฟล์สำรอง','บันทึกตำแหน่งที่เก็บไฟล์สำรอง']]
];

const ymdToUtc_ = ymd => { const [y, m, d] = ymd.split('-').map(Number); return Date.UTC(y, m - 1, d); };
const utcToYmd_ = t => new Date(t).toISOString().slice(0, 10);
/** Occurrence k of a schedule. Monthly plans keep the start's day of month, falling back to the month's last day. */
function pmOccurrence_(startYmd, unit, every, k) {
  if (unit !== 'month') return utcToYmd_(ymdToUtc_(startYmd) + k * every * (unit === 'week' ? 7 : 1) * 864e5);
  const [y, m, d] = startYmd.split('-').map(Number), months = m - 1 + k * every;
  const year = y + Math.floor(months / 12), month = ((months % 12) + 12) % 12, lastDay = new Date(Date.UTC(year, month + 1, 0)).getUTCDate();
  return utcToYmd_(Date.UTC(year, month, Math.min(d, lastDay)));
}
/** Due dates of a schedule within [fromYmd, toYmd], never before the start. */
function pmOccurrencesBetween_(startYmd, unit, every, fromYmd, toYmd, limit) {
  // A month is counted as 31 days so the starting index can only undershoot; the loop then walks forward.
  const stepDays = unit === 'month' ? 31 * every : (unit === 'week' ? 7 : 1) * every;
  let k = Math.max(0, Math.floor((ymdToUtc_(fromYmd) - ymdToUtc_(startYmd)) / 864e5 / stepDays) - 1);
  const out = [];
  for (let date = pmOccurrence_(startYmd, unit, every, k); date <= toYmd && out.length < (limit || 500); date = pmOccurrence_(startYmd, unit, every, ++k)) if (date >= fromYmd) out.push(date);
  return out;
}
function pmNextDue_(startYmd, unit, every, todayYmd) { return pmOccurrencesBetween_(startYmd, unit, every, todayYmd, '9999-12-31', 1)[0]; }
function scriptYmd_(value) { return Utilities.formatDate(value instanceof Date ? value : new Date(value), Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
const isActive_ = x => x.active === true || String(x.active) === 'TRUE';

function listPmData(token) {
  const user = requireUser_(token, PM_VIEW_ROLES), today = scriptYmd_(new Date());
  const assets = new Map(rows_('assets').map(a => [String(a.assetId), a])), users = new Map(rows_('users').map(u => [String(u.userId), u]));
  const checkTypes = rows_('checkTypes').map(t => ({ checkTypeId: t.checkTypeId, name: t.name, items: parseJson_(t.itemsJson, []), active: isActive_(t) }));
  const typeNames = new Map(checkTypes.map(t => [String(t.checkTypeId), t.name]));
  const plans = rows_('plans').filter(p => user.role !== 'Technician' || String(p.assigneeId) === String(user.userId)).map(p => {
    const asset = assets.get(String(p.assetId)), startDate = scriptYmd_(p.startDate), active = isActive_(p);
    return { planId: p.planId, assetId: p.assetId, assetLabel: asset ? assetLabel_(asset) : p.assetId, assetStatus: asset ? asset.assetStatus : '', checkTypeId: p.checkTypeId, checkTypeName: typeNames.get(String(p.checkTypeId)) || '', assigneeId: p.assigneeId, assigneeName: (users.get(String(p.assigneeId)) || {}).fullName || '', unit: p.unit, every: Number(p.every), startDate, active, note: p.note, nextDue: active ? pmNextDue_(startDate, p.unit, Number(p.every), today) : '' };
  });
  return jsonSafe_({ checkTypes, plans, today });
}

function saveCheckType(token, data) {
  requireUser_(token, ['Admin']); data = data || {};
  const name = String(data.name || '').trim(), items = (Array.isArray(data.items) ? data.items : []).map(s => String(s || '').trim()).filter(Boolean);
  if (!name || name.length > 80) throw new Error('กรุณาระบุชื่อประเภทการตรวจเช็ค (ไม่เกิน 80 ตัวอักษร)');
  if (!items.length || items.length > 50 || items.some(s => s.length > 120)) throw new Error('รายการตรวจต้องมี 1 ถึง 50 ข้อ ข้อละไม่เกิน 120 ตัวอักษร');
  const active = data.active !== false;
  return withScriptLock_(() => {
    const types = freshRows_('checkTypes');
    if (types.some(t => isActive_(t) && String(t.name).toLowerCase() === name.toLowerCase() && String(t.checkTypeId) !== String(data.checkTypeId || ''))) throw new Error('มีประเภทการตรวจเช็คชื่อนี้แล้ว');
    if (data.checkTypeId) {
      if (!types.some(t => String(t.checkTypeId) === String(data.checkTypeId))) throw new Error('ไม่พบประเภทการตรวจเช็ค');
      if (!active && freshRows_('plans').some(p => isActive_(p) && String(p.checkTypeId) === String(data.checkTypeId))) throw new Error('ยังมีแผนที่ใช้งานประเภทนี้อยู่ กรุณาพักแผนเหล่านั้นก่อน');
      updateObject_('checkTypes', 'checkTypeId', data.checkTypeId, { name, itemsJson: JSON.stringify(items), active });
      return { checkTypeId: data.checkTypeId };
    }
    const checkTypeId = Utilities.getUuid();
    appendObject_('checkTypes', { checkTypeId, name, itemsJson: JSON.stringify(items), active: true, createdAt: new Date() });
    return { checkTypeId };
  });
}

function savePlan(token, data) {
  requireUser_(token, ['Admin']); data = data || {};
  const unit = String(data.unit || ''), every = Number(data.every), startDate = String(data.startDate || ''), note = String(data.note || '').trim(), active = data.active !== false;
  if (!PM_UNITS.includes(unit)) throw new Error('หน่วยความถี่ไม่ถูกต้อง');
  if (!Number.isInteger(every) || every < 1 || every > 365) throw new Error('ความถี่ต้องเป็นจำนวนเต็ม 1 ถึง 365');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(startDate)) throw new Error('กรุณาระบุวันเริ่มแผน');
  const asset = rows_('assets').find(a => String(a.assetId) === String(data.assetId));
  if (!asset || asset.assetStatus === 'DISPOSED') throw new Error('กรุณาเลือกทรัพย์สินที่ยังใช้งานอยู่');
  if (!rows_('checkTypes').some(t => isActive_(t) && String(t.checkTypeId) === String(data.checkTypeId))) throw new Error('กรุณาเลือกประเภทการตรวจเช็ค');
  if (!rows_('users').some(u => isActive_(u) && PM_ASSIGNEE_ROLES.includes(u.role) && String(u.userId) === String(data.assigneeId))) throw new Error('กรุณาเลือกผู้รับผิดชอบที่เป็นเจ้าหน้าที่หรือช่าง');
  const record = { assetId: asset.assetId, checkTypeId: data.checkTypeId, assigneeId: data.assigneeId, unit, every, startDate: Utilities.parseDate(startDate, Session.getScriptTimeZone(), 'yyyy-MM-dd'), note, active, updatedAt: new Date() };
  return withScriptLock_(() => {
    const plans = freshRows_('plans');
    if (active && plans.some(p => isActive_(p) && String(p.assetId) === String(asset.assetId) && String(p.checkTypeId) === String(data.checkTypeId) && String(p.planId) !== String(data.planId || ''))) throw new Error('ทรัพย์สินนี้มีแผนประเภทเดียวกันที่ใช้งานอยู่แล้ว');
    if (data.planId) {
      if (!plans.some(p => String(p.planId) === String(data.planId))) throw new Error('ไม่พบแผน');
      updateObject_('plans', 'planId', data.planId, record);
      return { planId: data.planId };
    }
    const planId = Utilities.getUuid();
    appendObject_('plans', Object.assign(record, { planId, createdAt: new Date() }));
    return { planId };
  });
}

function optionalRows_(key) { return sheet_(key) ? rows_(key) : []; }
const CALENDAR_MAX_DAYS = 100;
/** One round trip for the calendar: repairs reported in the range, PM due dates with done/overdue/upcoming, and warranty end dates. */
function getCalendarData(token, from, to) {
  const user = requireUser_(token, PM_VIEW_ROLES);
  from = String(from || ''); to = String(to || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(from) || !/^\d{4}-\d{2}-\d{2}$/.test(to) || to < from) throw new Error('ช่วงวันที่ไม่ถูกต้อง');
  if ((ymdToUtc_(to) - ymdToUtc_(from)) / 864e5 > CALENDAR_MAX_DAYS) throw new Error('แสดงปฏิทินได้ครั้งละไม่เกิน ' + CALENDAR_MAX_DAYS + ' วัน');
  const today = scriptYmd_(new Date()), assets = new Map(optionalRows_('assets').map(a => [String(a.assetId), a]));
  const users = new Map(rows_('users').map(u => [String(u.userId), u])), types = new Map(optionalRows_('checkTypes').map(t => [String(t.checkTypeId), t]));
  const done = new Map(optionalRows_('inspections').map(i => [i.planId + '|' + scriptYmd_(i.dueDate), i]));
  const pm = [];
  optionalRows_('plans').filter(p => isActive_(p) && (user.role !== 'Technician' || String(p.assigneeId) === String(user.userId))).forEach(p => {
    const asset = assets.get(String(p.assetId)), type = types.get(String(p.checkTypeId)) || {};
    pmOccurrencesBetween_(scriptYmd_(p.startDate), p.unit, Number(p.every), from, to, 400).forEach(dueDate => {
      const inspection = done.get(p.planId + '|' + dueDate);
      pm.push({ planId: p.planId, dueDate, assetId: p.assetId, assetLabel: asset ? assetLabel_(asset) : p.assetId, checkTypeId: p.checkTypeId, checkTypeName: type.name || '', items: parseJson_(type.itemsJson, []), assigneeId: p.assigneeId, assigneeName: (users.get(String(p.assigneeId)) || {}).fullName || '', status: inspection ? 'done' : dueDate < today ? 'overdue' : 'upcoming', inspectionId: inspection ? inspection.inspectionId : '', result: inspection ? inspection.result : '' });
    });
  });
  const warranties = [...assets.values()].filter(a => a.warrantyExpire && a.assetStatus !== 'DISPOSED').map(a => ({ assetId: a.assetId, assetLabel: assetLabel_(a), date: scriptYmd_(a.warrantyExpire) })).filter(w => w.date >= from && w.date <= to);
  return jsonSafe_({ repairs: listRepairs(token, from, to), pm: pm.slice(0, 2000), warranties, today });
}

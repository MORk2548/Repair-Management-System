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
// Every Session/Utilities call crosses into Google's services; look the zone up once per execution.
let scriptTz_ = null;
function scriptYmd_(value) { return Utilities.formatDate(value instanceof Date ? value : new Date(value), scriptTz_ || (scriptTz_ = Session.getScriptTimeZone()), 'yyyy-MM-dd'); }
/** True when value's instant lies within two days of [fromYmd, toYmd], a margin wider than any time zone offset, so only those rows need scriptYmd_. */
function nearRange_(value, fromYmd, toYmd) { const t = new Date(value).getTime(); return t >= ymdToUtc_(fromYmd) - 2 * 864e5 && t <= ymdToUtc_(toYmd) + 3 * 864e5; }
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
const CALENDAR_MAX_DAYS = 100, PM_EARLY_DAYS = 7, PM_REMINDER_LOOKBACK_DAYS = 30;
/** Due dates within [from, to] of plans passing planFilter, marked done (with its inspection), overdue, or upcoming. Paused plans are skipped unless includePausedDone, which keeps only their recorded rounds. */
function pmOccurrences_(from, to, planFilter, includePausedDone) {
  const today = scriptYmd_(new Date()), assets = new Map(optionalRows_('assets').map(a => [String(a.assetId), a]));
  const users = new Map(rows_('users').map(u => [String(u.userId), u])), types = new Map(optionalRows_('checkTypes').map(t => [String(t.checkTypeId), t]));
  const done = new Map(optionalRows_('inspections').filter(i => nearRange_(i.dueDate, from, to)).map(i => [i.planId + '|' + scriptYmd_(i.dueDate), i]));
  const out = [];
  optionalRows_('plans').filter(p => (isActive_(p) || includePausedDone) && planFilter(p)).forEach(p => {
    const active = isActive_(p);
    const asset = assets.get(String(p.assetId)), type = types.get(String(p.checkTypeId)) || {}, assignee = users.get(String(p.assigneeId)) || {};
    pmOccurrencesBetween_(scriptYmd_(p.startDate), p.unit, Number(p.every), from, to, 400).forEach(dueDate => {
      const ins = done.get(p.planId + '|' + dueDate);
      if (!active && !ins) return;
      out.push({ planId: p.planId, dueDate, assetId: p.assetId, assetLabel: asset ? assetLabel_(asset) : p.assetId, assetBranch: asset ? asset.branch : '', checkTypeId: p.checkTypeId, checkTypeName: type.name || '', items: parseJson_(type.itemsJson, []), assigneeId: p.assigneeId, assigneeName: assignee.fullName || '', assigneeEmail: assignee.email || '',
        status: ins ? 'done' : dueDate < today ? 'overdue' : 'upcoming',
        inspection: ins ? { inspectionId: ins.inspectionId, result: ins.result, items: parseJson_(ins.itemsJson, []), note: ins.note, inspectedByName: ins.inspectedByName, inspectedAt: ins.inspectedAt, repairId: ins.repairId, repairTicketNo: ins.repairTicketNo } : null });
    });
  });
  return out;
}
/** One round trip for the calendar: repairs reported in the range, PM due dates with done/overdue/upcoming, and warranty end dates.
 * Each check type's item list goes once in checkItems instead of on every PM occurrence, which would repeat it per due date. */
function getCalendarData(token, from, to) {
  const user = requireUser_(token, PM_VIEW_ROLES);
  from = String(from || ''); to = String(to || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(from) || !/^\d{4}-\d{2}-\d{2}$/.test(to) || to < from) throw new Error('ช่วงวันที่ไม่ถูกต้อง');
  if ((ymdToUtc_(to) - ymdToUtc_(from)) / 864e5 > CALENDAR_MAX_DAYS) throw new Error('แสดงปฏิทินได้ครั้งละไม่เกิน ' + CALENDAR_MAX_DAYS + ' วัน');
  const checkItems = {};
  const pm = pmOccurrences_(from, to, p => user.role !== 'Technician' || String(p.assigneeId) === String(user.userId)).slice(0, 2000).map(({ assigneeEmail, items, ...o }) => { checkItems[o.checkTypeId] = items; return o; });
  const warranties = optionalRows_('assets').filter(a => a.warrantyExpire && a.assetStatus !== 'DISPOSED' && nearRange_(a.warrantyExpire, from, to)).map(a => ({ assetId: a.assetId, assetLabel: assetLabel_(a), date: scriptYmd_(a.warrantyExpire) })).filter(w => w.date >= from && w.date <= to);
  return jsonSafe_({ repairs: listRepairs(token, from, to), pm, checkItems, warranties, today: scriptYmd_(new Date()) });
}

/** Saves one PM result. A failed check can open a repair for the asset in the same lock, so the inspection always points at its repair. */
function recordInspection(token, data) {
  const user = requireUser_(token, ['Admin','Officer','Technician']); data = data || {};
  const plan = rows_('plans').find(p => String(p.planId) === String(data.planId));
  if (!plan) throw new Error('ไม่พบแผนบำรุงรักษา');
  if (user.role === 'Technician' && String(plan.assigneeId) !== String(user.userId)) throw new Error('คุณไม่มีสิทธิ์บันทึกผลของแผนนี้');
  const dueDate = String(data.dueDate || ''), today = scriptYmd_(new Date());
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dueDate) || pmOccurrencesBetween_(scriptYmd_(plan.startDate), plan.unit, Number(plan.every), dueDate, dueDate, 1)[0] !== dueDate) throw new Error('วันที่ไม่ตรงกับรอบของแผน');
  if (dueDate > utcToYmd_(ymdToUtc_(today) + PM_EARLY_DAYS * 864e5)) throw new Error('บันทึกผลล่วงหน้าได้ไม่เกิน ' + PM_EARLY_DAYS + ' วัน');
  const type = rows_('checkTypes').find(t => String(t.checkTypeId) === String(plan.checkTypeId)) || {}, items = parseJson_(type.itemsJson, []);
  if (!Array.isArray(data.results) || data.results.length !== items.length) throw new Error('ผลการตรวจไม่ครบทุกข้อ');
  const note = String(data.note || '').trim(); if (note.length > 500) throw new Error('หมายเหตุไม่เกิน 500 ตัวอักษร');
  const checks = items.map((item, i) => ({ item, ok: data.results[i] === true })), result = checks.every(c => c.ok) ? 'PASS' : 'FAIL';
  const asset = rows_('assets').find(a => String(a.assetId) === String(plan.assetId)) || { assetId: plan.assetId, assetName: plan.assetId };
  let repairFields = null;
  if (result === 'FAIL' && data.createRepair) {
    const title = String(data.repairTitle || '').trim(), category = rows_('categories').find(c => String(c.categoryId) === String(data.categoryId) && isActive_(c));
    if (!title || title.length > 180) throw new Error('กรุณาระบุอาการสำหรับใบแจ้งซ่อม (ไม่เกิน 180 ตัวอักษร)');
    if (!category) throw new Error('กรุณาเลือกหมวดหมู่ของใบแจ้งซ่อม');
    const failed = checks.filter(c => !c.ok).map(c => '- ' + c.item).join('\n');
    repairFields = { reporterId: user.userId, reporterName: user.fullName, title, categoryId: category.categoryId, categoryName: category.name, branch: asset.branch || user.branch || '', location: asset.location || asset.hostName || '-', details: 'ผลตรวจ PM ' + (type.name || '') + ' รอบ ' + dueDate + ' ไม่ผ่าน:\n' + failed + (note ? '\nหมายเหตุ: ' + note : ''), assetId: asset.assetId, assetLabel: asset.assetType ? assetLabel_(asset) : String(asset.assetId) };
  }
  const saved = withScriptLock_(() => {
    if (freshRows_('inspections').some(i => String(i.planId) === String(plan.planId) && scriptYmd_(i.dueDate) === dueDate)) throw new Error('รอบนี้บันทึกผลไปแล้ว');
    const repair = repairFields ? insertRepair_(repairFields, 'สร้างจากผลตรวจ PM') : null, inspectionId = Utilities.getUuid();
    appendObject_('inspections', { inspectionId, planId: plan.planId, dueDate: Utilities.parseDate(dueDate, Session.getScriptTimeZone(), 'yyyy-MM-dd'), assetId: plan.assetId, checkTypeId: plan.checkTypeId, result, itemsJson: JSON.stringify(checks), note, inspectedBy: user.userId, inspectedByName: user.fullName, inspectedAt: new Date(), repairId: repair ? repair.repairId : '', repairTicketNo: repair ? repair.ticketNo : '' });
    return { inspectionId, result, repair };
  });
  return { inspectionId: saved.inspectionId, result: saved.result, repairId: saved.repair ? saved.repair.repairId : '', ticketNo: saved.repair ? saved.repair.ticketNo : '', notifications: saved.repair ? notifySafely_(() => notifyNewRepair_(saved.repair)) : null };
}

/** Daily trigger handler: one email per assignee listing PM checks due today or overdue within the last 30 days. */
function notifyOverduePm(e) { requireTrigger_(e); return sendPmReminders_(); }
function sendPmReminders_() {
  const today = scriptYmd_(new Date()), from = utcToYmd_(ymdToUtc_(today) - PM_REMINDER_LOOKBACK_DAYS * 864e5);
  const byAssignee = new Map();
  pmOccurrences_(from, today, () => true).filter(o => o.status !== 'done').forEach(o => { if (!byAssignee.has(o.assigneeId)) byAssignee.set(o.assigneeId, []); byAssignee.get(o.assigneeId).push(o); });
  const escapeHtml = v => String(v == null ? '' : v).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  let sent = 0, missing = 0, skipped = 0;
  byAssignee.forEach(list => {
    const email = String(list[0].assigneeEmail || '').trim();
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) { missing++; return; }
    if (MailApp.getRemainingDailyQuota() < 1) { skipped++; return; }
    list.sort((a, b) => a.dueDate.localeCompare(b.dueDate));
    const rows = list.map(o => '<tr><td style="padding:8px 10px;border-bottom:1px solid #E2E8F0;color:' + (o.status === 'overdue' ? '#B91C1C' : '#172554') + '">' + escapeHtml(o.dueDate) + (o.status === 'overdue' ? ' (เกินกำหนด)' : ' (วันนี้)') + '</td><td style="padding:8px 10px;border-bottom:1px solid #E2E8F0">' + escapeHtml(o.checkTypeName) + '</td><td style="padding:8px 10px;border-bottom:1px solid #E2E8F0">' + escapeHtml(o.assetLabel) + '</td></tr>').join('');
    const appUrl = ScriptApp.getService().getUrl();
    MailApp.sendEmail({ to: email, name: 'Repair Desk', subject: 'งานตรวจเช็ค PM ที่ต้องทำ ' + list.length + ' รายการ',
      body: ['งานตรวจเช็ค PM ที่ครบกำหนดหรือเกินกำหนด', ...list.map(o => o.dueDate + ' ' + o.checkTypeName + ' ' + o.assetLabel + (o.status === 'overdue' ? ' (เกินกำหนด)' : '')), 'เปิดระบบ: ' + appUrl].join('\n'),
      htmlBody: '<div style="font-family:Arial,Tahoma,sans-serif;color:#172554;max-width:620px"><h2 style="font-size:18px">งานตรวจเช็ค PM ที่ต้องทำ ' + list.length + ' รายการ</h2><table style="border-collapse:collapse;width:100%;font-size:13px">' + rows + '</table><p><a href="' + escapeHtml(appUrl) + '" style="display:inline-block;margin-top:14px;padding:10px 18px;background:#1E40AF;color:#fff;border-radius:8px;text-decoration:none">เปิดปฏิทินงาน</a></p></div>' });
    sent++;
  });
  console.log('PM reminders sent: ' + sent + ', assignees without email: ' + missing + ', skipped for quota: ' + skipped);
  return { sent, missing, skipped };
}

const PM_REPORT_ROLES = ['Admin','Officer','Director'], PM_REPORT_MAX_DAYS = 366;
/** PM rounds due between from and the earlier of to/today, for compliance reporting. Future rounds are left out because they cannot be late yet. */
function getPmReport(token, from, to) {
  requireUser_(token, PM_REPORT_ROLES);
  from = String(from || ''); to = String(to || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(from) || !/^\d{4}-\d{2}-\d{2}$/.test(to) || to < from) throw new Error('ช่วงวันที่ไม่ถูกต้อง');
  if ((ymdToUtc_(to) - ymdToUtc_(from)) / 864e5 > PM_REPORT_MAX_DAYS) throw new Error('รายงาน PM เลือกช่วงได้ไม่เกิน 1 ปี');
  const today = scriptYmd_(new Date()), until = to < today ? to : today;
  const rows = until < from ? [] : pmOccurrences_(from, until, () => true, true).map(o => ({ dueDate: o.dueDate, planId: o.planId, assetId: o.assetId, assetLabel: o.assetLabel, assetBranch: o.assetBranch, checkTypeName: o.checkTypeName, assigneeId: o.assigneeId, assigneeName: o.assigneeName, status: o.status,
    result: o.inspection ? o.inspection.result : '', inspectedAt: o.inspection ? o.inspection.inspectedAt : '', inspectedByName: o.inspection ? o.inspection.inspectedByName : '', onTime: !!o.inspection && scriptYmd_(o.inspection.inspectedAt) <= o.dueDate, repairTicketNo: o.inspection ? o.inspection.repairTicketNo : '' }));
  return jsonSafe_({ rows, today, until });
}

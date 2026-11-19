/** IT asset register: list, create/edit with role-limited fields, and bulk CSV import. Assets are never deleted, only marked DISPOSED. */
const ASSET_FIELDS = ['assetName','assetType','brand','model','serialNo','hostName','branch','location','currentUser','department','purchaseDate','warrantyExpire','note'];
const ASSET_STATUSES = ['ACTIVE','REPAIR','DEFECT','DISPOSED'];
const ASSET_INITIAL_TYPES = ['Desktop PC','Notebook','Monitor','Printer / Scanner','อุปกรณ์เครือข่าย'];
const ASSET_VIEW_ROLES = ['Admin','Officer','Technician','Director'];
const ASSET_FULL_EDIT_ROLES = ['Admin','Officer'];
// Technicians may register new assets but only update where an existing one is and who holds it.
const ASSET_TECH_FIELDS = ['location','currentUser','department','note'];

function listAssets(token) {
  requireUser_(token, ASSET_VIEW_ROLES);
  return jsonSafe_({ assets: rows_('assets'), types: assetTypeNames_() });
}
function assetTypeNames_() { return rows_('assetTypes').filter(t => t.active === true || String(t.active) === 'TRUE').map(t => String(t.name)); }

/** Validates one submitted asset and returns sheet-ready values; throws a Thai message on bad input. */
function cleanAsset_(data, types) {
  const a = {};
  ASSET_FIELDS.forEach(f => { a[f] = String(data[f] == null ? '' : data[f]).trim(); });
  if (!a.assetName || a.assetName.length > 120) throw new Error('กรุณาระบุชื่ออุปกรณ์ (ไม่เกิน 120 ตัวอักษร)');
  const type = types.find(t => t.toLowerCase() === a.assetType.toLowerCase());
  if (!type) throw new Error('ประเภทอุปกรณ์ "' + a.assetType + '" ไม่มีในระบบ');
  a.assetType = type;
  ['purchaseDate','warrantyExpire'].forEach(f => {
    if (!a[f]) return;
    if (!/^\d{4}-\d{2}-\d{2}$/.test(a[f])) throw new Error('วันที่ต้องอยู่ในรูปแบบ ปปปป-ดด-วว (ค.ศ.)');
    a[f] = Utilities.parseDate(a[f], Session.getScriptTimeZone(), 'yyyy-MM-dd');
  });
  return a;
}
function serialTaken_(assets, serialNo, exceptId) {
  const key = String(serialNo || '').toLowerCase();
  return !!key && assets.some(x => String(x.serialNo).toLowerCase() === key && String(x.assetId) !== String(exceptId || ''));
}
function nextAssetNumber_(assets) { return assets.reduce((max, x) => Math.max(max, Number((String(x.assetId).match(/^AST-(\d+)$/) || [])[1] || 0)), 0) + 1; }
function assetId_(n) { return 'AST-' + String(n).padStart(5, '0'); }

function saveAsset(token, data) {
  const user = requireUser_(token, ['Admin','Officer','Technician']); data = data || {};
  const full = ASSET_FULL_EDIT_ROLES.includes(user.role), types = assetTypeNames_();
  return withScriptLock_(() => {
    const assets = freshRows_('assets'), now = new Date();
    if (data.assetId) {
      const existing = assets.find(x => String(x.assetId) === String(data.assetId));
      if (!existing) throw new Error('ไม่พบทรัพย์สิน');
      const merged = Object.assign({}, existing, full ? data : Object.fromEntries(ASSET_TECH_FIELDS.map(f => [f, data[f]])));
      ['purchaseDate','warrantyExpire'].forEach(f => { if (merged[f] instanceof Date) merged[f] = Utilities.formatDate(merged[f], Session.getScriptTimeZone(), 'yyyy-MM-dd'); });
      const clean = cleanAsset_(merged, types);
      if (serialTaken_(assets, clean.serialNo, existing.assetId)) throw new Error('S/N นี้มีอยู่ในทะเบียนแล้ว');
      const patch = Object.assign(full ? clean : Object.fromEntries(ASSET_TECH_FIELDS.map(f => [f, clean[f]])), { updatedAt: now });
      if (full && data.assetStatus !== undefined) {
        if (!ASSET_STATUSES.includes(data.assetStatus)) throw new Error('สถานะอุปกรณ์ไม่ถูกต้อง');
        patch.assetStatus = data.assetStatus;
      }
      updateObject_('assets', 'assetId', existing.assetId, patch);
      return { assetId: existing.assetId };
    }
    const clean = cleanAsset_(data, types);
    if (serialTaken_(assets, clean.serialNo)) throw new Error('S/N นี้มีอยู่ในทะเบียนแล้ว');
    const assetId = assetId_(nextAssetNumber_(assets));
    appendObject_('assets', Object.assign(clean, { assetId, assetStatus: 'ACTIVE', createdAt: now, updatedAt: now }));
    return { assetId };
  });
}

/** Appends valid rows in one write. A row is skipped when its S/N exists, or, lacking an S/N, when the same name and type exist, so re-importing a file adds nothing. */
function importAssets(token, rows) {
  requireUser_(token, ASSET_FULL_EDIT_ROLES);
  if (!Array.isArray(rows) || !rows.length || rows.length > 1000) throw new Error('ไฟล์ต้องมี 1 ถึง 1000 รายการ');
  const types = assetTypeNames_();
  return withScriptLock_(() => {
    const assets = freshRows_('assets'), now = new Date(), added = [], skipped = [];
    let n = nextAssetNumber_(assets);
    rows.forEach((row, i) => {
      try {
        const clean = cleanAsset_(row || {}, types);
        const pool = assets.concat(added);
        if (serialTaken_(pool, clean.serialNo)) throw new Error('S/N ' + clean.serialNo + ' มีอยู่แล้ว');
        if (!clean.serialNo && pool.some(x => String(x.assetName).toLowerCase() === clean.assetName.toLowerCase() && String(x.assetType) === clean.assetType)) throw new Error('ไม่มี S/N และมี "' + clean.assetName + '" ประเภทเดียวกันอยู่แล้ว');
        added.push(Object.assign(clean, { assetId: assetId_(n++), assetStatus: 'ACTIVE', createdAt: now, updatedAt: now }));
      } catch (e) { skipped.push({ line: i + 2, reason: e.message }); }
    });
    if (added.length) {
      const sh = sheet_('assets'), headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
      sh.getRange(sh.getLastRow() + 1, 1, added.length, headers.length).setValues(added.map(a => headers.map(h => a[h] === undefined ? '' : a[h])));
      markWritten_('assets');
    }
    return { added: added.length, skipped };
  });
}

/** Picker data for the repair form: every signed-in role may see which assets exist, minus disposed ones. */
function lookupAssets(token) {
  requireUser_(token);
  if (!sheet_('assets')) return [];
  return jsonSafe_(rows_('assets').filter(a => a.assetStatus !== 'DISPOSED').map(a => ({ assetId: a.assetId, assetName: a.assetName, assetType: a.assetType, brand: a.brand, model: a.model, serialNo: a.serialNo, hostName: a.hostName, branch: a.branch, location: a.location, currentUser: a.currentUser, department: a.department })));
}
function assetLabel_(a) { return a.assetId + ' · ' + a.assetName + (a.brand || a.model ? ' (' + [a.brand, a.model].filter(String).join(' ') + ')' : ''); }

/** Keeps ACTIVE/REPAIR in step with repairs in progress; DEFECT and DISPOSED are manual decisions and stay put. Call inside the script lock. */
function syncAssetStatus_(assetId) {
  if (!assetId) return;
  const asset = freshRows_('assets').find(a => String(a.assetId) === String(assetId));
  if (!asset || !['ACTIVE','REPAIR'].includes(asset.assetStatus)) return;
  const want = freshRows_('repairs').some(r => String(r.assetId) === String(assetId) && r.status === 'กำลังซ่อม') ? 'REPAIR' : 'ACTIVE';
  if (want !== asset.assetStatus) updateObject_('assets', 'assetId', asset.assetId, { assetStatus: want, updatedAt: new Date() });
}

function getAssetHistory(token, assetId) {
  const user = requireUser_(token, ASSET_VIEW_ROLES);
  return jsonSafe_(visibleRepairs_(user).filter(r => String(r.assetId) === String(assetId)).sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt)).map(repairView_));
}

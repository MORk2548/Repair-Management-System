/** Authentication, session and user administration. Passwords are salted SHA-256 hashes. */
// Counted per username, known or not, so failures look the same either way; a lock only delays, it never disables the account.
const LOGIN_MAX_FAILS = 5, LOGIN_LOCK_MINUTES = 15;
function login(username, password, rememberMe) {
  username=String(username||'').trim().toLowerCase(); password=String(password||'');
  if(!username||!password) throw new Error('กรุณากรอกชื่อผู้ใช้และรหัสผ่าน');
  const user=rows_('users').find(u=>String(u.username).toLowerCase()===username && (u.active===true || String(u.active)==='TRUE'));
  const cache=CacheService.getScriptCache(), failKey='loginfail:'+username, fails=Number(cache.get(failKey)||0);
  if(fails>=LOGIN_MAX_FAILS)throw new Error('ล็อกอินผิดหลายครั้ง บัญชีนี้ถูกล็อกชั่วคราว กรุณาลองใหม่ใน '+LOGIN_LOCK_MINUTES+' นาที');
  if(!user || !verifyPassword_(password,user)){cache.put(failKey,String(fails+1),LOGIN_LOCK_MINUTES*60);throw new Error('ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง');}
  cache.remove(failKey);
  if(!String(user.passwordHash).startsWith('v2$'))updateObject_('users','userId',user.userId,{passwordHash:passwordHash_(password,String(user.salt))});
  const token=Utilities.getUuid()+Utilities.getUuid(), expires=new Date(Date.now()+(rememberMe?30*24:12)*60*60*1000);
  // Login and logout both rewrite Sessions; without one lock a logout could delete a row that a prune just shifted.
  withScriptLock_(()=>{pruneExpiredSessions_();appendObject_('sessions',{tokenHash:hashToken_(token,'session'),userId:user.userId,expiresAt:expires});});
  return {token, user:publicUser_(user)};
}
function pruneExpiredSessions_() {
  const sh=sheet_('sessions'), values=sh.getDataRange().getValues();
  if(values.length<2)return 0;
  const col=values[0].indexOf('expiresAt'), now=Date.now(), width=values[0].length;
  const keep=values.slice(1).filter(r=>new Date(r[col]).getTime()>=now), removed=values.length-1-keep.length;
  if(!removed)return 0;
  sh.getRange(2,1,values.length-1,width).clearContent();
  if(keep.length)sh.getRange(2,1,keep.length,width).setValues(keep.map(r=>r.map(toCell_)));
  markWritten_('sessions');
  return removed;
}
function getSession(token) {
  if(!token) return null;
  const hash=hashToken_(String(token),'session'), session=rows_('sessions').find(s=>String(s.tokenHash)===hash);
  if(!session || new Date(session.expiresAt).getTime()<Date.now()) return null;
  const user=rows_('users').find(u=>String(u.userId)===String(session.userId) && (u.active===true||String(u.active)==='TRUE'));
  return user?publicUser_(user):null;
}
/** Lets any signed-in user replace their own password after proving the current one; their other devices are signed out. */
function changeMyPassword(token, currentPassword, newPassword) {
  const me=requireUser_(token); currentPassword=String(currentPassword||''); newPassword=String(newPassword||'');
  if(newPassword.length<8)throw new Error('รหัสผ่านใหม่ต้องมีอย่างน้อย 8 ตัวอักษร');
  if(newPassword===currentPassword)throw new Error('รหัสผ่านใหม่ต้องไม่ซ้ำกับรหัสผ่านเดิม');
  return withScriptLock_(()=>{
    const user=freshRows_('users').find(u=>String(u.userId)===String(me.userId));
    if(!user||!verifyPassword_(currentPassword,user))throw new Error('รหัสผ่านเดิมไม่ถูกต้อง');
    const salt=Utilities.getUuid();
    updateObject_('users','userId',user.userId,{salt,passwordHash:passwordHash_(newPassword,salt)});
    return {signedOutOtherSessions:deleteSessions_(user.userId,hashToken_(String(token),'session'))};
  });
}
/** Deletes every session of userId except the one whose hash is keepHash. Call inside the script lock. */
function deleteSessions_(userId, keepHash) {
  const sh=sheet_('sessions'), data=sh.getDataRange().getValues(); let removed=0;
  for(let i=data.length-1;i>0;i--)if(String(data[i][1])===String(userId)&&String(data[i][0])!==keepHash){sh.deleteRow(i+1);removed++;}
  if(removed)markWritten_('sessions');
  return removed;
}
function logout(token) {
  if(!token)return true;
  const hash=hashToken_(String(token),'session');
  withScriptLock_(()=>{const sh=sheet_('sessions'), data=sh.getDataRange().getValues();for(let i=data.length-1;i>0;i--)if(String(data[i][0])===hash)sh.deleteRow(i+1);markWritten_('sessions');});
  return true;
}
function requireUser_(token, roles) {
  const user=getSession(token); if(!user)throw new Error('SESSION_EXPIRED');
  if(roles && roles.indexOf(user.role)<0)throw new Error('คุณไม่มีสิทธิ์ทำรายการนี้');
  return user;
}
function listUsers(token) {
  requireUser_(token,['Admin']);
  return jsonSafe_(rows_('users').map(u=>({userId:u.userId,username:u.username,fullName:u.fullName,email:u.email||'',role:u.role,department:u.department,branch:u.branch||'',position:u.position,active:u.active})))
    .filter(u=>u.active===true||String(u.active)==='TRUE');
}
function saveUser(token, data) {
  requireUser_(token,['Admin']); data=data||{};
  const username=String(data.username||'').trim().toLowerCase(), fullName=String(data.fullName||'').trim(), role=String(data.role||'');
  const email=String(data.email||'').trim();
  if(!/^[a-z0-9._-]{3,40}$/.test(username))throw new Error('ชื่อผู้ใช้ต้องมี 3–40 ตัวอักษร (a-z, 0-9, . _ -)');
  if(!fullName)throw new Error('กรุณาระบุชื่อ-นามสกุล');
  if(email&&!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email))throw new Error('รูปแบบอีเมลไม่ถูกต้อง');
  if(APP.roles.indexOf(role)<0)throw new Error('บทบาทไม่ถูกต้อง');
  const isActiveAdmin=u=>u.role==='Admin'&&(u.active===true||String(u.active)==='TRUE');
  return withScriptLock_(()=>{
    const all=freshRows_('users'), existing=all.find(u=>String(u.userId)===String(data.userId));
    if(all.some(u=>String(u.username).toLowerCase()===username&&String(u.userId)!==String(data.userId)))throw new Error('ชื่อผู้ใช้นี้มีอยู่แล้ว');
    const branch=String(data.branch||'').trim();
    if(branch && !branchOptions_().some(b=>b.name===branch))throw new Error('กรุณาเลือกสาขาจากรายการที่กำหนด');
    const record={username,fullName,email,role,department:String(data.department||''),branch,position:String(data.position||''),active:true};
    if(existing){
      if(isActiveAdmin(existing)&&role!=='Admin'&&!all.some(u=>isActiveAdmin(u)&&String(u.userId)!==String(existing.userId)))throw new Error('ต้องมีผู้ดูแลระบบ (Admin) อย่างน้อย 1 คน จึงเปลี่ยนบทบาทของบัญชีนี้ไม่ได้');
      if(data.password){if(String(data.password).length<8)throw new Error('รหัสผ่านต้องมีอย่างน้อย 8 ตัวอักษร');const salt=Utilities.getUuid();record.salt=salt;record.passwordHash=passwordHash_(String(data.password),salt);}
      updateObject_('users','userId',existing.userId,record);
      // A reset is usually because the account is lost or shared, so its other devices must sign in again with the new password.
      return {userId:existing.userId,signedOutSessions:data.password?deleteSessions_(existing.userId,hashToken_(String(token),'session')):0};
    }
    if(String(data.password||'').length<8)throw new Error('รหัสผ่านต้องมีอย่างน้อย 8 ตัวอักษร');
    const salt=Utilities.getUuid(); record.userId=Utilities.getUuid();record.salt=salt;record.passwordHash=passwordHash_(String(data.password),salt);record.createdAt=new Date();
    appendObject_('users',record);return {userId:record.userId};
  });
}
function deleteUser(token, userId) {
  const me=requireUser_(token,['Admin']);
  if(String(me.userId)===String(userId))throw new Error('ไม่สามารถลบบัญชีที่กำลังใช้งานอยู่');
  const user=rows_('users').find(u=>String(u.userId)===String(userId)); if(!user)throw new Error('ไม่พบผู้ใช้');
  // A deactivated assignee keeps receiving the job and its PM reminders, so the work has to move first.
  const jobs=rows_('repairs').filter(r=>String(r.assigneeId)===String(userId)&&r.status==='กำลังซ่อม');
  const plans=(sheet_('plans')?rows_('plans'):[]).filter(p=>String(p.assigneeId)===String(userId)&&(p.active===true||String(p.active)==='TRUE'));
  if(jobs.length||plans.length)throw new Error('โอนงานก่อนปิดบัญชีนี้: '+[jobs.length?'งานกำลังซ่อม '+jobs.length+' งาน ('+jobs.slice(0,5).map(r=>r.ticketNo).join(', ')+(jobs.length>5?' และอื่น ๆ':'')+') ใช้ปุ่มเปลี่ยนผู้รับผิดชอบในงาน':'',plans.length?'แผน PM '+plans.length+' แผน แก้ผู้รับผิดชอบในเมนูแผนบำรุงรักษา':''].filter(Boolean).join(' และ '));
  updateObject_('users','userId',userId,{active:false}); return true;
}

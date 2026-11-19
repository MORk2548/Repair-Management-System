/** Authentication, session and user administration. Passwords are salted SHA-256 hashes. */
function login(username, password, rememberMe) {
  username=String(username||'').trim().toLowerCase(); password=String(password||'');
  if(!username||!password) throw new Error('กรุณากรอกชื่อผู้ใช้และรหัสผ่าน');
  const user=rows_('users').find(u=>String(u.username).toLowerCase()===username && (u.active===true || String(u.active)==='TRUE'));
  if(!user || hashPassword_(password,String(user.salt))!==String(user.passwordHash)) throw new Error('ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง');
  const token=Utilities.getUuid()+Utilities.getUuid(), expires=new Date(Date.now()+(rememberMe?30*24:12)*60*60*1000);
  withSessionsLock_(()=>{pruneExpiredSessions_();appendObject_('sessions',{tokenHash:hashPassword_(token,'session'),userId:user.userId,expiresAt:expires});});
  return {token, user:publicUser_(user)};
}
// Login and logout both rewrite Sessions; without one lock a logout could delete a row that a prune just shifted.
function withSessionsLock_(fn) {
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try{return fn();}finally{lock.releaseLock();}
}
function pruneExpiredSessions_() {
  const sh=sheet_('sessions'), values=sh.getDataRange().getValues();
  if(values.length<2)return 0;
  const col=values[0].indexOf('expiresAt'), now=Date.now(), width=values[0].length;
  const keep=values.slice(1).filter(r=>new Date(r[col]).getTime()>=now), removed=values.length-1-keep.length;
  if(!removed)return 0;
  sh.getRange(2,1,values.length-1,width).clearContent();
  if(keep.length)sh.getRange(2,1,keep.length,width).setValues(keep);
  markWritten_('sessions');
  return removed;
}
function getSession(token) {
  if(!token) return null;
  const hash=hashPassword_(String(token),'session'), session=rows_('sessions').find(s=>String(s.tokenHash)===hash);
  if(!session || new Date(session.expiresAt).getTime()<Date.now()) return null;
  const user=rows_('users').find(u=>String(u.userId)===String(session.userId) && (u.active===true||String(u.active)==='TRUE'));
  return user?publicUser_(user):null;
}
function logout(token) {
  if(!token)return true;
  const hash=hashPassword_(String(token),'session');
  withSessionsLock_(()=>{const sh=sheet_('sessions'), data=sh.getDataRange().getValues();for(let i=data.length-1;i>0;i--)if(String(data[i][0])===hash)sh.deleteRow(i+1);markWritten_('sessions');});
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
  const all=rows_('users'), existing=all.find(u=>String(u.userId)===String(data.userId));
  if(all.some(u=>String(u.username).toLowerCase()===username&&String(u.userId)!==String(data.userId)))throw new Error('ชื่อผู้ใช้นี้มีอยู่แล้ว');
  const branch=String(data.branch||'').trim();
  if(branch && !branchOptions_().some(b=>b.name===branch))throw new Error('กรุณาเลือกสาขาจากรายการที่กำหนด');
  const record={username,fullName,email,role,department:String(data.department||''),branch,position:String(data.position||''),active:true};
  if(existing){
    if(data.password){if(String(data.password).length<8)throw new Error('รหัสผ่านต้องมีอย่างน้อย 8 ตัวอักษร');const salt=Utilities.getUuid();record.salt=salt;record.passwordHash=hashPassword_(String(data.password),salt);}
    updateObject_('users','userId',existing.userId,record); return {userId:existing.userId};
  }
  if(String(data.password||'').length<8)throw new Error('รหัสผ่านต้องมีอย่างน้อย 8 ตัวอักษร');
  const salt=Utilities.getUuid(); record.userId=Utilities.getUuid();record.salt=salt;record.passwordHash=hashPassword_(String(data.password),salt);record.createdAt=new Date();
  appendObject_('users',record);return {userId:record.userId};
}
function deleteUser(token, userId) {
  const me=requireUser_(token,['Admin']);
  if(String(me.userId)===String(userId))throw new Error('ไม่สามารถลบบัญชีที่กำลังใช้งานอยู่');
  const user=rows_('users').find(u=>String(u.userId)===String(userId)); if(!user)throw new Error('ไม่พบผู้ใช้');
  updateObject_('users','userId',userId,{active:false}); return true;
}

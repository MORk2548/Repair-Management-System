/** Repair workflows, role-filtered read models, dashboard and category administration. */
const RECENT_DAYS=90, CLOSED_STATUSES=['เสร็จสิ้น','ยกเลิก'];
// The quota banner is a hint; a quota lookup failure must not stop the app from loading.
function mailQuotaOrNull_() { try { return MailApp.getRemainingDailyQuota(); } catch (e) { return null; } }
function visibleRepairs_(user) {
  const repairs=rows_('repairs');
  return user.role==='User'?repairs.filter(r=>String(r.reporterId)===String(user.userId)):repairs;
}
function repairView_(row) { const {filesJson,afterFilesJson,historyJson,...r}=row; return {...r,files:parseJson_(filesJson,[]),afterFiles:parseJson_(afterFilesJson,[]),history:parseJson_(historyJson,[]),canRespond:completionState_(row).canRespond}; }
const RESPOND_DAYS=7;
/** A completed job waits for its reporter for RESPOND_DAYS after the latest completion; a confirm entry after it, or the deadline passing, closes the window. */
function completionState_(repair) {
  if(repair.status!=='เสร็จสิ้น')return {canRespond:false};
  const history=parseJson_(repair.historyJson,[]);let i=history.length-1;
  while(i>=0&&!(history[i].status==='เสร็จสิ้น'&&!history[i].confirmed))i--;
  const completedAt=new Date(i>=0?history[i].at:repair.updatedAt).getTime(), confirmed=history.slice(i+1).some(h=>h.confirmed);
  return {canRespond:!confirmed&&Date.now()-completedAt<=RESPOND_DAYS*864e5};
}
/** Sends open jobs and jobs closed in the last RECENT_DAYS; older ones load on demand through listRepairs. */
function getAppData(token) {
  const user=requireUser_(token), categories=rows_('categories').filter(c=>c.active===true||String(c.active)==='TRUE');
  const all=visibleRepairs_(user), cutoff=Date.now()-RECENT_DAYS*24*60*60*1000;
  const recent=all.filter(r=>!CLOSED_STATUSES.includes(r.status)||new Date(r.updatedAt).getTime()>=cutoff);
  return jsonSafe_({user,categories,branches:branchOptions_(),repairs:recent.map(repairView_),olderCount:all.length-recent.length,recentDays:RECENT_DAYS,users:user.role==='Admin'?listUsers(token):[],mailQuota:user.role==='Admin'?mailQuotaOrNull_():null,schema:user.role==='Admin'?schemaProblems_():[],reporters:['Admin','Officer'].includes(user.role)?rows_('users').filter(u=>u.active===true||String(u.active)==='TRUE').map(({userId,fullName,branch,department,role})=>({userId,fullName,branch,department,role})):[],staff:['Admin','Officer'].includes(user.role)?rows_('users').filter(u=>(u.active===true||String(u.active)==='TRUE')&&['Admin','Officer','Technician'].includes(u.role)).map(u=>({userId:u.userId,fullName:u.fullName,role:u.role,branch:u.branch||''})):[]});
}
/** Repairs created between from and to (yyyy-MM-dd, script timezone, inclusive); empty bounds are open. */
function listRepairs(token,from,to) {
  const user=requireUser_(token), tz=Session.getScriptTimeZone();
  const bound=(value,time)=>{
    value=String(value||'');if(!value)return null;
    if(!/^\d{4}-\d{2}-\d{2}$/.test(value))throw new Error('รูปแบบวันที่ไม่ถูกต้อง');
    return Utilities.parseDate(value+' '+time,tz,'yyyy-MM-dd HH:mm:ss').getTime();
  };
  const start=bound(from,'00:00:00'), end=bound(to,'23:59:59');
  return jsonSafe_(visibleRepairs_(user).filter(r=>{const t=new Date(r.createdAt).getTime();return (start===null||t>=start)&&(end===null||t<=end+999);}).map(repairView_));
}
function branchOptions_() {
  const options=rows_('branches').filter(b=>b.active===true||String(b.active)==='TRUE').map(b=>({branchId:b.branchId,name:String(b.name)}));
  const known=new Set(options.map(b=>b.name.toLowerCase()));
  rows_('users').forEach(u=>{const name=String(u.branch||'').trim();if(name&&!known.has(name.toLowerCase())){options.push({branchId:'legacy-'+name,name});known.add(name.toLowerCase());}});
  return options;
}
function parseJson_(s,fallback){try{return s?JSON.parse(s):fallback;}catch(e){return fallback;}}
function sendRepairNotification_(recipients,eventType,repair) {
  const summary={sent:0,failed:0,missing:0}, unique=new Map();
  recipients.forEach(user=>{
    const email=String(user.email||'').trim();
    if(!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)){summary.missing++;return;}
    if(!unique.has(email.toLowerCase()))unique.set(email.toLowerCase(),email);
  });
  const copy={new:{subject:'มีงานแจ้งซ่อมใหม่ ',heading:'มีงานแจ้งซ่อมใหม่',intro:'มีรายการใหม่รอเจ้าหน้าที่รับงาน',button:'เปิดรายการแจ้งซ่อม'},accepted:{subject:'ช่างรับงานแล้ว ',heading:'ช่างรับงานและเริ่มซ่อมแล้ว',intro:'รายการที่คุณแจ้งมีช่างรับงานแล้ว และอยู่ระหว่างดำเนินการซ่อม',button:'ติดตามสถานะงาน'},completed:{subject:'ปิดงานซ่อมแล้ว ',heading:'งานซ่อมเสร็จสิ้น',intro:'รายการที่คุณแจ้งดำเนินการเสร็จแล้ว กรุณาตรวจและกดยืนยันผลในระบบภายใน 7 วัน หากยังพบปัญหาให้กด "ยังไม่หาย"',button:'เปิดรายละเอียดงาน'},assigned:{subject:'มอบหมายงานซ่อม ',heading:'คุณได้รับมอบหมายงานซ่อม',intro:'เจ้าหน้าที่มอบหมายงานนี้ให้คุณดำเนินการ',button:'เปิดงานซ่อม'},reopened:{subject:'ผู้แจ้งขอเปิดงานใหม่ ',heading:'ผู้แจ้งแจ้งว่าปัญหายังไม่หาย',intro:'ผู้แจ้งตรวจแล้วพบว่าปัญหายังไม่หาย งานกลับมาอยู่ในสถานะกำลังซ่อม',button:'เปิดงานซ่อม'},opened:{subject:'เปิดงานแจ้งซ่อมให้คุณแล้ว ',heading:'เจ้าหน้าที่เปิดงานแจ้งซ่อมให้คุณแล้ว',intro:'เจ้าหน้าที่บันทึกปัญหาที่คุณแจ้งเข้าระบบแล้ว ติดตามสถานะได้จากเมนูรายการของฉัน',button:'ติดตามสถานะงาน'},cancelled:{subject:'ยกเลิกรายการแจ้งซ่อม ',heading:'รายการแจ้งซ่อมถูกยกเลิก',intro:'เจ้าหน้าที่ยกเลิกรายการที่คุณแจ้ง หากยังต้องการให้ซ่อม กรุณาแจ้งใหม่หรือติดต่อเจ้าหน้าที่',button:'เปิดรายการแจ้งซ่อม'}}[eventType];
  const subject=copy.subject+repair.ticketNo;
  const escapeHtml=value=>String(value==null?'':value).replace(/[&<>"']/g,char=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[char]));
  const appUrl=ScriptApp.getService().getUrl(), urgency=String(repair.urgency||'ปกติ');
  const urgencyColors={ด่วน:{bg:'#FEE2E2',fg:'#B91C1C'},ปกติ:{bg:'#DBEAFE',fg:'#1D4ED8'},ต่ำ:{bg:'#DCFCE7',fg:'#15803D'}};
  const urgencyColor=urgencyColors[urgency]||urgencyColors.ปกติ;
  const fields=[['อาการ / ปัญหา',repair.title],['อุปกรณ์',repair.assetLabel],['สาขา',repair.branch],['สถานที่',repair.location],['ผู้แจ้ง',repair.reporterName],['ช่างผู้รับงาน',repair.assigneeName],['หมายเหตุจากเจ้าหน้าที่',repair.staffNote],['เหตุผลจากผู้แจ้ง',repair.reporterNote]];
  const detailRows=fields.filter(([,value])=>value).map(([label,value])=>'<tr><td style="padding:11px 0;color:#64748B;font-size:13px;vertical-align:top;width:122px">'+escapeHtml(label)+'</td><td style="padding:11px 0;color:#172554;font-size:14px;font-weight:600;border-bottom:1px solid #E2E8F0">'+escapeHtml(value)+'</td></tr>').join('');
  const heading=copy.heading, intro=copy.intro;
  const body=[heading,'เลขที่: '+repair.ticketNo,...fields.filter(([,value])=>value).map(([label,value])=>label+': '+value),'ความเร่งด่วน: '+urgency,'สถานะ: '+repair.status,'เปิดระบบ: '+appUrl].join('\n');
  const htmlBody='<!doctype html><html><body style="margin:0;padding:24px 12px;background:#F3F4F6;font-family:Arial,Tahoma,sans-serif;color:#172554"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="max-width:620px;margin:0 auto;background:#FFFFFF;border:1px solid #E2E8F0;border-radius:16px;overflow:hidden"><tr><td style="padding:22px 28px;background:#1E3A8A;color:#FFFFFF"><div style="font-size:12px;letter-spacing:1.5px;font-weight:700;color:#BFDBFE">REPAIR DESK</div><div style="margin-top:8px;font-size:22px;line-height:1.35;font-weight:700">'+heading+'</div></td></tr><tr><td style="padding:26px 28px 12px"><p style="margin:0 0 18px;color:#475569;font-size:14px;line-height:1.7">'+intro+'</p><div style="padding:16px 18px;background:#EFF6FF;border:1px solid #DBEAFE;border-radius:12px"><div style="font-size:12px;color:#64748B">เลขที่ใบแจ้งซ่อม</div><div style="margin-top:4px;font-size:25px;line-height:1.3;font-weight:700;color:#1E40AF">'+escapeHtml(repair.ticketNo)+'</div></div><table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="margin-top:14px;border-collapse:collapse">'+detailRows+'<tr><td style="padding:11px 0;color:#64748B;font-size:13px;vertical-align:top">ความเร่งด่วน</td><td style="padding:8px 0;border-bottom:1px solid #E2E8F0"><span style="display:inline-block;padding:5px 10px;border-radius:999px;background:'+urgencyColor.bg+';color:'+urgencyColor.fg+';font-size:12px;font-weight:700">'+escapeHtml(urgency)+'</span></td></tr><tr><td style="padding:11px 0;color:#64748B;font-size:13px;vertical-align:top">สถานะ</td><td style="padding:11px 0;color:#172554;font-size:14px;font-weight:700">'+escapeHtml(repair.status)+'</td></tr></table><div style="padding:18px 0 24px"><a href="'+escapeHtml(appUrl)+'" style="display:inline-block;padding:12px 20px;background:#1E40AF;border-radius:9px;color:#FFFFFF;text-decoration:none;font-size:14px;font-weight:700">'+copy.button+'</a></div></td></tr><tr><td style="padding:16px 28px;background:#F8FAFC;border-top:1px solid #E2E8F0;color:#64748B;font-size:12px;line-height:1.6">อีเมลนี้ส่งอัตโนมัติจากระบบแจ้งซ่อม Repair Desk<br>หากปุ่มเปิดระบบไม่ทำงาน ให้ใช้ลิงก์นี้: <a href="'+escapeHtml(appUrl)+'" style="color:#1D4ED8">เปิดระบบแจ้งซ่อม</a></td></tr></table></body></html>';
  unique.forEach(email=>{
    if(MailApp.getRemainingDailyQuota()<1){summary.failed++;summary.quotaExhausted=true;return;}
    try{MailApp.sendEmail({to:email,subject,body,htmlBody,name:'Repair Desk'});summary.sent++;}
    catch(error){summary.failed++;console.error('Repair email notification failed for '+eventType+': '+error.message);}
  });
  return summary;
}
/** New jobs go to staff of the job's branch plus staff with no branch (the central team), not every staff member: each recipient counts against the daily MailApp quota. */
function notifyNewRepair_(repair) {
  const branch=String(repair.branch||'').trim();
  const recipients=rows_('users').filter(user=>(user.active===true||String(user.active)==='TRUE')&&['Admin','Officer','Technician'].includes(user.role)&&(!String(user.branch||'').trim()||String(user.branch).trim()===branch));
  return sendRepairNotification_(recipients,'new',repair);
}
function notifyReporter_(eventType,repair) {
  const reporter=rows_('users').find(user=>String(user.userId)===String(repair.reporterId));
  return sendRepairNotification_(reporter?[reporter]:[],eventType,repair);
}
function notifySafely_(callback) {
  try { return callback(); }
  catch(error) { console.error('Repair notification preparation failed: '+error.message); return {sent:0,failed:1,missing:0}; }
}
function getDashboard(token) {
  const user=requireUser_(token), all=rows_('repairs');
  const list=user.role==='User'?all.filter(r=>String(r.reporterId)===String(user.userId)):all;
  const stats={total:list.length,waiting:list.filter(r=>['รอรับงาน','รอประเมิน','รออนุมัติ'].includes(r.status)).length,inProgress:list.filter(r=>r.status==='กำลังซ่อม').length,completed:list.filter(r=>r.status==='เสร็จสิ้น').length};
  const categories=rows_('categories').filter(c=>c.active===true||String(c.active)==='TRUE').map(c=>({name:c.name,color:c.color,count:list.filter(r=>String(r.categoryId)===String(c.categoryId)).length}));
  // Month starts in the script zone are computed once and each repair is bucketed by timestamp; formatting every repair's date per month cost two service calls each.
  const tz=Session.getScriptTimeZone(), now=new Date(), monthStart=i=>new Date(now.getFullYear(),now.getMonth()-i,1);
  const bounds=[5,4,3,2,1,0,-1].map(i=>Utilities.parseDate(Utilities.formatDate(monthStart(i),tz,'yyyy-MM')+'-01 00:00:00',tz,'yyyy-MM-dd HH:mm:ss').getTime()), counts=[0,0,0,0,0,0];
  list.forEach(r=>{const t=new Date(r.createdAt).getTime();for(let m=0;m<6;m++)if(t>=bounds[m]&&t<bounds[m+1]){counts[m]++;break;}});
  const monthly=[5,4,3,2,1,0].map((i,m)=>({label:Utilities.formatDate(monthStart(i),tz,'MMM yy'),count:counts[m]}));
  return {stats,categories,monthly};
}
/** Checks files the caller uploaded through startUpload: in the upload folder, uploaded by this user, an image. Returns the stored file records. */
function validateUploadedFiles_(user,submitted) {
  if(submitted!==undefined&&submitted!==null&&!Array.isArray(submitted))throw new Error('ข้อมูลไฟล์แนบไม่ถูกต้อง');
  const submittedFiles=submitted||[];
  if(submittedFiles.length>10)throw new Error('แนบไฟล์ได้ไม่เกิน 10 ไฟล์ต่อรายการ');
  const folderId=PropertiesService.getScriptProperties().getProperty('UPLOAD_FOLDER_ID'),seenFiles=new Set();
  return submittedFiles.map(f=>{
    const fileId=String(f&&f.id||'').trim();
    if(!fileId||seenFiles.has(fileId))throw new Error('ข้อมูลไฟล์แนบไม่ถูกต้อง');
    seenFiles.add(fileId);
    let file;
    try{file=Drive.Files.get(fileId,{fields:'id,name,mimeType,parents,appProperties,trashed'});}catch(e){throw new Error('ไม่พบไฟล์แนบหรือไม่สามารถตรวจสอบสิทธิ์ได้');}
    if(file.trashed||!(file.parents||[]).includes(folderId)||!file.appProperties||String(file.appProperties.repairUploaderId)!==String(user.userId))throw new Error('ไฟล์แนบนี้ไม่ได้อัปโหลดโดยบัญชีของคุณ กรุณาเลือกไฟล์อัปโหลดใหม่');
    if(!/^image\/(jpeg|png|gif|webp|heic)$/.test(String(file.mimeType||'')))throw new Error('ชนิดไฟล์แนบไม่รองรับ');
    return {id:file.id,name:file.name,mimeType:file.mimeType,url:'https://drive.google.com/open?id='+encodeURIComponent(file.id)};
  });
}
const INTAKE_CHANNELS={phone:'โทรศัพท์','walk-in':'มาแจ้งด้วยตนเอง',email:'อีเมล'};
/** Users report their own jobs; Admins and Officers record one on a reporter's behalf when it arrives by phone, in person or by email. */
function createRepair(token,data) {
  const user=requireUser_(token,['User','Admin','Officer']);data=data||{};
  const onBehalf=user.role!=='User';
  const reporter=onBehalf?rows_('users').find(u=>String(u.userId)===String(data.reporterId)&&(u.active===true||String(u.active)==='TRUE')):user;
  if(!reporter)throw new Error('กรุณาเลือกผู้แจ้งจากรายชื่อ');
  if(onBehalf&&!INTAKE_CHANNELS[data.channel])throw new Error('กรุณาเลือกช่องทางที่รับแจ้ง');
  const title=String(data.title||'').trim(), location=String(data.location||'').trim(), category=rows_('categories').find(c=>String(c.categoryId)===String(data.categoryId)&&(c.active===true||String(c.active)==='TRUE'));
  if(!title||title.length>180)throw new Error('กรุณาระบุอาการ/ปัญหา (ไม่เกิน 180 ตัวอักษร)');
  if(!location)throw new Error('กรุณาระบุสถานที่/ห้อง'); if(!category)throw new Error('กรุณาเลือกหมวดหมู่');
  const urgency=String(data.urgency||'ปกติ');if(['ต่ำ','ปกติ','ด่วน'].indexOf(urgency)<0)throw new Error('ระดับความเร่งด่วนไม่ถูกต้อง');
  const branch=String(data.branch||reporter.branch||'').trim();if(!branch||!branchOptions_().some(b=>b.name===branch))throw new Error('กรุณาเลือกสาขาที่ถูกต้อง');
  let asset=null;if(data.assetId){asset=rows_('assets').find(a=>String(a.assetId)===String(data.assetId));if(!asset||asset.assetStatus==='DISPOSED')throw new Error('ไม่พบอุปกรณ์ที่เลือก กรุณาเลือกจากรายการใหม่');}
  const files=validateUploadedFiles_(user,data.files);
  const repair=withScriptLock_(()=>insertRepair_({reporterId:reporter.userId,reporterName:reporter.fullName,title,categoryId:category.categoryId,categoryName:category.name,branch,location,details:String(data.details||''),urgency,filesJson:JSON.stringify(files),assetId:asset?asset.assetId:'',assetLabel:asset?assetLabel_(asset):''},onBehalf?'เปิดงานแทนโดย '+user.fullName+' ('+INTAKE_CHANNELS[data.channel]+')':'สร้างรายการแจ้งซ่อม',user.fullName));
  const result={repairId:repair.repairId,ticketNo:repair.ticketNo,notifications:notifySafely_(()=>notifyNewRepair_(repair))};
  if(onBehalf)result.reporterNotifications=notifySafely_(()=>notifyReporter_('opened',repair));
  return result;
}
/** Issues the next RE-yy/nnn number and appends a waiting repair. Call inside the script lock. */
function insertRepair_(fields,historyNote,by) {
  const year=Number(Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyy'))+543, counter=sheet_('counters'), values=counter.getDataRange().getValues();
  let number=1,row=-1;for(let i=1;i<values.length;i++)if(Number(values[i][0])===year){number=Number(values[i][1])+1;row=i+1;break;}
  if(row<0)counter.appendRow([year,number]);else counter.getRange(row,2).setValue(number);
  const now=new Date();
  const repair=Object.assign({estimate:'',approvedAmount:'',assigneeId:'',assigneeName:'',filesJson:'[]',cancelledAt:'',assetId:'',assetLabel:'',details:'',urgency:'ปกติ'},fields,{repairId:Utilities.getUuid(),ticketNo:'RE-'+String(year).slice(-2)+'/'+String(number).padStart(3,'0'),createdAt:now,updatedAt:now,status:'รอรับงาน',historyJson:JSON.stringify([{at:now.toISOString(),status:'รอรับงาน',by:by||fields.reporterName,note:historyNote}])});
  appendObject_('repairs',repair);
  return repair;
}
function updateRepairStatus(token,repairId,action,data) {
  const user=requireUser_(token,['Admin','Officer','Technician','Director']);data=data||{};
  const transitions={accept:{from:['รอรับงาน','รอประเมิน','รออนุมัติ'],to:'กำลังซ่อม',roles:['Admin','Officer','Technician']},complete:{from:['กำลังซ่อม'],to:'เสร็จสิ้น',roles:['Admin','Officer','Technician']},cancel:{from:['รอรับงาน','รอประเมิน','รออนุมัติ'],to:'ยกเลิก',roles:['Admin','Officer']},assign:{from:['รอรับงาน','รอประเมิน','รออนุมัติ','กำลังซ่อม'],to:'กำลังซ่อม',roles:['Admin','Officer']}};
  const tr=transitions[action];if(!tr||tr.roles.indexOf(user.role)<0)throw new Error('คุณไม่มีสิทธิ์เปลี่ยนสถานะนี้');
  const assignee=action==='assign'?rows_('users').find(u=>String(u.userId)===String(data.assigneeId)&&(u.active===true||String(u.active)==='TRUE')&&['Admin','Officer','Technician'].includes(u.role)):null;
  if(action==='assign'&&!assignee)throw new Error('กรุณาเลือกผู้รับผิดชอบที่เป็นเจ้าหน้าที่หรือช่าง');
  const afterFiles=action==='complete'?validateUploadedFiles_(user,data.files):[];
  const lock=LockService.getScriptLock();lock.waitLock(10000);let changedRepair=null,wasWaiting=false;
  try {
    const repair=freshRows_('repairs').find(r=>String(r.repairId)===String(repairId));
    if(!repair)throw new Error('ไม่พบรายการแจ้งซ่อม');
    if(tr.from.indexOf(repair.status)<0)throw new Error('สถานะรายการเปลี่ยนไปแล้ว กรุณาโหลดข้อมูลใหม่');
    const patch={status:tr.to,updatedAt:new Date()}, note=String(data.note||'').trim();
    if(action==='cancel'&&!note)throw new Error('กรุณาระบุเหตุผลที่ยกเลิก');
    wasWaiting=repair.status!=='กำลังซ่อม';
    if(action==='accept'){patch.assigneeId=user.userId;patch.assigneeName=user.fullName;}
    if(action==='assign'){patch.assigneeId=assignee.userId;patch.assigneeName=assignee.fullName;}
    if(afterFiles.length)patch.afterFilesJson=JSON.stringify(afterFiles);
    if(action==='complete'&&data.amount!==undefined&&data.amount!==''){const amount=Number(data.amount);if(!Number.isFinite(amount)||amount<0)throw new Error('ค่าใช้จ่ายไม่ถูกต้อง');patch.approvedAmount=amount;}
    const history=parseJson_(repair.historyJson,[]);history.push({at:new Date().toISOString(),status:tr.to,by:user.fullName,note:note||(action==='assign'?'มอบหมายให้ '+assignee.fullName:defaultActionNote_(action)),amount:patch.approvedAmount});patch.historyJson=JSON.stringify(history);
    updateObject_('repairs','repairId',repairId,patch);
    changedRepair=Object.assign({},repair,patch,{staffNote:action==='cancel'?note:''});
    syncAssetStatus_(repair.assetId);
  } finally {lock.releaseLock();}
  // Reassigning a job already in progress changes nothing for the reporter, so only the first start notifies them.
  const reporterEvent={accept:'accepted',complete:'completed',cancel:'cancelled',assign:wasWaiting?'accepted':''}[action];
  const result={notifications:reporterEvent?notifySafely_(()=>notifyReporter_(reporterEvent,changedRepair)):null};
  if(action==='assign'&&String(assignee.userId)!==String(user.userId))result.assigneeNotifications=notifySafely_(()=>sendRepairNotification_([assignee],'assigned',changedRepair));
  return result;
}
function defaultActionNote_(a){return {accept:'ช่างรับงาน',complete:'ปิดงานซ่อม',cancel:'ยกเลิกรายการ'}[a]||'';}
const COMPLETION_RESPONSES={confirm:{to:'เสร็จสิ้น',note:()=>'ผู้แจ้งยืนยันว่าซ่อมเรียบร้อย',confirmed:true},reopen:{to:'กำลังซ่อม',note:reason=>'ผู้แจ้งขอเปิดงานใหม่: '+reason,needsReason:true}};
/** The reporter accepts a completed job, or sends it back to its assignee with a reason. */
function respondToCompletion(token,repairId,action,reason) {
  const user=requireUser_(token,['User']), response=COMPLETION_RESPONSES[action];
  if(!response)throw new Error('คำขอไม่ถูกต้อง');
  reason=String(reason||'').trim();if(response.needsReason&&!reason)throw new Error('กรุณาระบุอาการที่ยังพบ');
  const changed=withScriptLock_(()=>{
    const repair=freshRows_('repairs').find(r=>String(r.repairId)===String(repairId));
    if(!repair||String(repair.reporterId)!==String(user.userId))throw new Error('ไม่พบรายการแจ้งซ่อม');
    if(!completionState_(repair).canRespond)throw new Error('รายการนี้ยืนยันผลไปแล้ว หรือพ้นกำหนด '+RESPOND_DAYS+' วันหลังปิดงาน');
    const history=parseJson_(repair.historyJson,[]);history.push(Object.assign({at:new Date().toISOString(),status:response.to,by:user.fullName,note:response.note(reason)},response.confirmed?{confirmed:true}:{}));
    const patch={historyJson:JSON.stringify(history)};if(response.to!==repair.status){patch.status=response.to;patch.updatedAt=new Date();}
    updateObject_('repairs','repairId',repairId,patch);if(patch.status)syncAssetStatus_(repair.assetId);
    return Object.assign({},repair,patch,{reporterNote:reason});
  });
  const assignee=action==='reopen'?rows_('users').find(u=>String(u.userId)===String(changed.assigneeId)):null;
  return {notifications:assignee?notifySafely_(()=>sendRepairNotification_([assignee],'reopened',changed)):null};
}
function cancelMyRepair(token,repairId) {
  const user=requireUser_(token,['User']),lock=LockService.getScriptLock();lock.waitLock(10000);
  try {
    const repair=freshRows_('repairs').find(r=>String(r.repairId)===String(repairId));
    if(!repair||String(repair.reporterId)!==String(user.userId))throw new Error('ไม่พบรายการแจ้งซ่อม');
    if(['รอรับงาน','รอประเมิน','รออนุมัติ'].indexOf(repair.status)<0)throw new Error('รายการนี้เริ่มดำเนินการแล้ว ไม่สามารถยกเลิกได้');
    const history=parseJson_(repair.historyJson,[]);history.push({at:new Date().toISOString(),status:'ยกเลิก',by:user.fullName,note:'ผู้แจ้งยกเลิกรายการ'});
    updateObject_('repairs','repairId',repairId,{status:'ยกเลิก',updatedAt:new Date(),cancelledAt:new Date(),historyJson:JSON.stringify(history)});syncAssetStatus_(repair.assetId);return true;
  } finally {lock.releaseLock();}
}
function saveCategory(token,data) {
  requireUser_(token,['Admin']);const name=String(data.name||'').trim(), color=String(data.color||''),icon=String(data.icon||'');
  if(!name)throw new Error('กรุณาระบุชื่อหมวดหมู่');if(!/^#[0-9a-fA-F]{6}$/.test(color))throw new Error('สีไม่ถูกต้อง');if(!/^fa-[a-z0-9-]+$/.test(icon))throw new Error('ไอคอนต้องเป็น Font Awesome class เช่น fa-bolt');
  const existing=rows_('categories').find(c=>String(c.categoryId)===String(data.categoryId));
  if(existing){updateObject_('categories','categoryId',existing.categoryId,{name,color,icon,active:true});return existing.categoryId;}
  const id=Utilities.getUuid();appendObject_('categories',{categoryId:id,name,color,icon,active:true,createdAt:new Date()});return id;
}
function deleteCategory(token,id) {
  requireUser_(token,['Admin']);if(rows_('repairs').some(r=>String(r.categoryId)===String(id)))throw new Error('หมวดหมู่นี้มีรายการแจ้งซ่อมใช้งานอยู่ จึงลบไม่ได้');
  updateObject_('categories','categoryId',id,{active:false});return true;
}
function saveBranch(token,name) {
  requireUser_(token,['Admin']);name=String(name||'').trim();if(!name||name.length>80)throw new Error('ระบุชื่อสาขาไม่เกิน 80 ตัวอักษร');
  if(branchOptions_().some(b=>b.name.toLowerCase()===name.toLowerCase()))throw new Error('มีสาขานี้อยู่แล้ว');
  const id=Utilities.getUuid();appendObject_('branches',{branchId:id,name,active:true,createdAt:new Date()});return id;
}
function deleteBranch(token,id) {
  const branch=rows_('branches').find(b=>String(b.branchId)===String(id));if(!branch)throw new Error('ไม่พบสาขา');
  requireUser_(token,['Admin']);if(rows_('users').some(u=>String(u.branch)===String(branch.name)))throw new Error('สาขานี้ถูกใช้งานโดยบัญชีผู้ใช้');
  if(rows_('repairs').some(r=>String(r.branch)===String(branch.name)))throw new Error('สาขานี้มีรายการแจ้งซ่อมอยู่');
  updateObject_('branches','branchId',id,{active:false});return true;
}

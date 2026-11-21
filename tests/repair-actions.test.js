const unq=x=>typeof x==='string'&&x[0]==="'"?x.slice(1):x;
const fs=require('fs'),vm=require('vm'),assert=require('assert'),crypto=require('crypto'),path=require('path'),dir=process.argv[2]||path.join(__dirname,'..'),D=864e5,now=Date.now();
function fakeSheet(rows){return{rows,getDataRange:()=>({getValues:()=>rows.map(r=>r.slice())}),getLastColumn:()=>rows[0].length,getLastRow:()=>rows.length,
 getRange:(r,c,nr=1,nc=1)=>({getValues:()=>rows.slice(r-1,r-1+nr).map(x=>x.slice(c-1,c-1+nc)),setValue(v){rows[r-1][c-1]=unq(v);},setValues(v){v.forEach((x,i)=>rows[r-1+i]=x.map(unq));}}),appendRow(v){rows.push(v.map(unq));},deleteRow(i){rows.splice(i-1,1);}};}
const mails=[];
const ctx={console:{log(){},error(){}},Date,JSON,String,Number,Error,Object,Set,Map,Math,Array,
 CacheService:{getScriptCache:()=>({get:()=>null,put(){},remove(){}})},
 Utilities:{getUuid:()=>crypto.randomUUID(),computeDigest:(_,s)=>[...crypto.createHash('sha256').update(typeof s==='string'?s:Buffer.from(s.map(b=>b&255))).digest()],base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),DigestAlgorithm:{},Charset:{},formatDate:(d,tz,f)=>f==='yyyy'?'2026':'2026-11-19',parseDate:s=>new Date(s+'T00:00:00+07:00')},
 Session:{getScriptTimeZone:()=>'Asia/Bangkok'},PropertiesService:{getScriptProperties:()=>({getProperty:()=>'X'})},LockService:{getScriptLock:()=>({tryLock(){this.waitLock();return true;},waitLock(){},releaseLock(){}})},
 MailApp:{sendEmail:m=>mails.push(m),getRemainingDailyQuota:()=>ctx.__quota},__quota:100,ScriptApp:{getService:()=>({getUrl:()=>'https://app'})}};
vm.createContext(ctx);['Code.gs','Auth.gs','Repairs.gs','Assets.gs','Maintenance.gs','DriveUpload.gs'].forEach(f=>vm.runInContext(fs.readFileSync(path.join(dir,f),'utf8'),ctx));
const H=s=>vm.runInContext(s,ctx),tok=id=>H(`hashToken_('${id}','session')`),J=v=>JSON.parse(JSON.stringify(v)),reset=()=>H('for (const k in rowsCache_) delete rowsCache_[k]');
const people=[['a1','Admin','A','admin@x.co',''],['o1','Officer','A','off@x.co','A'],['o2','Officer','B','offb@x.co','B'],['t1','Technician','ช่างเอ','tech@x.co','A'],['t2','Technician','ช่างบี','techb@x.co','B'],['d1','Director','D','dir@x.co',''],['u1','User','ผู้แจ้ง','user@x.co','A']];
const sheets={Users:fakeSheet([['userId','username','fullName','role','email','branch','active'],...people.map(([id,role,name,email,branch])=>[id,id,name,role,email,branch,true])]),
 Sessions:fakeSheet([['tokenHash','userId','expiresAt'],...people.map(([id])=>[tok(id),id,new Date(now+D)])]),
 Repairs:fakeSheet([['repairId','ticketNo','createdAt','updatedAt','reporterId','reporterName','title','categoryId','categoryName','branch','location','details','urgency','status','estimate','approvedAmount','assigneeId','assigneeName','filesJson','historyJson','cancelledAt','assetId','assetLabel','afterFilesJson']]),
 Counters:fakeSheet([['year','lastNumber']]),Categories:fakeSheet([['categoryId','name','active'],['c1','คอม',true]]),Branches:fakeSheet([['branchId','name','active'],['b1','A',true],['b2','B',true]])};
ctx.SpreadsheetApp={openById:()=>({getSheetByName:n=>sheets[n]||null})};
const call=(fn,...a)=>{reset();return J(ctx[fn](...a));};
const newRepair=(branch='A')=>call('createRepair','u1',{title:'จอดับ',location:'ชั้น 2',categoryId:'c1',branch,urgency:'ปกติ'});
const repair=id=>call('getAppData','a1').repairs.find(r=>r.repairId===id);

let r=newRepair();
assert.throws(()=>call('updateRepairStatus','t1',r.repairId,'cancel',{note:'ซ้ำ'}),/สิทธิ์/,'technicians cannot cancel');
assert.throws(()=>call('updateRepairStatus','o1',r.repairId,'cancel',{note:'  '}),/เหตุผล/,'staff cancel needs a reason');
mails.length=0;
call('updateRepairStatus','o1',r.repairId,'cancel',{note:'แจ้งซ้ำกับ RE-69/001'});
let row=repair(r.repairId);
assert.strictEqual(row.status,'ยกเลิก');assert.strictEqual(row.history.at(-1).note,'แจ้งซ้ำกับ RE-69/001','reason kept in history');
const toReporter=mails.find(m=>m.to==='user@x.co');
assert.ok(toReporter&&/ยกเลิก/.test(toReporter.subject),'reporter emailed on staff cancel');
assert.ok(toReporter.htmlBody.includes('แจ้งซ้ำกับ RE-69/001'),'email carries the reason');
assert.ok(!('estimate' in row)||row.estimate==='','no estimate is ever written');
mails.length=0;newRepair('B');
assert.deepStrictEqual(mails.map(m=>m.to).sort(),['admin@x.co','offb@x.co','techb@x.co'],'new job emails its branch staff and branchless staff only');
ctx.__quota=0;mails.length=0;
const starved=newRepair('B');
assert.strictEqual(mails.length,0,'nothing sent once the daily quota is spent');
assert.ok(starved.notifications.failed===3&&starved.notifications.quotaExhausted,'quota shortfall reported to the caller');
assert.strictEqual(call('getAppData','a1').mailQuota,0,'admin sees remaining quota');
assert.strictEqual(call('getAppData','o1').mailQuota,null,'others do not');
ctx.MailApp.getRemainingDailyQuota=()=>{throw new Error('not authorized');};
assert.strictEqual(call('getAppData','a1').mailQuota,null,'a failing quota lookup does not break app load');
ctx.MailApp.getRemainingDailyQuota=()=>ctx.__quota;ctx.__quota=100;

r=newRepair();
assert.ok(call('getAppData','o1').staff.some(s=>s.userId==='t2'),'officers get the staff list for assigning');
assert.deepStrictEqual(call('getAppData','t1').staff,[],'technicians do not');
assert.throws(()=>call('updateRepairStatus','t1',r.repairId,'assign',{assigneeId:'t2'}),/สิทธิ์/,'technicians cannot assign');
assert.throws(()=>call('updateRepairStatus','o1',r.repairId,'assign',{assigneeId:'u1'}),/ผู้รับผิดชอบ/,'only staff can be assigned');
mails.length=0;
let res=call('updateRepairStatus','o1',r.repairId,'assign',{assigneeId:'t2'});
row=repair(r.repairId);
assert.strictEqual(row.status,'กำลังซ่อม');assert.strictEqual(row.assigneeId,'t2');assert.strictEqual(row.assigneeName,'ช่างบี');
assert.strictEqual(row.history.at(-1).note,'มอบหมายให้ ช่างบี');
assert.ok(mails.some(m=>m.to==='user@x.co'&&/ช่างรับงาน/.test(m.subject)),'reporter told the job started');
assert.ok(mails.some(m=>m.to==='techb@x.co'&&/มอบหมาย/.test(m.subject)),'assignee told about the job');
mails.length=0;
call('updateRepairStatus','a1',r.repairId,'assign',{assigneeId:'t1',note:'ช่างบีลา'});
assert.strictEqual(repair(r.repairId).assigneeId,'t1','in-progress job can be reassigned');
assert.deepStrictEqual(mails.map(m=>m.to),['tech@x.co'],'reassignment emails only the new assignee');

const drive={F1:{id:'F1',name:'after.jpg',mimeType:'image/jpeg',parents:['X'],appProperties:{repairUploaderId:'t1'},trashed:false},F2:{id:'F2',name:'x.jpg',mimeType:'image/jpeg',parents:['X'],appProperties:{repairUploaderId:'u1'},trashed:false}};
ctx.Drive={Files:{get:id=>{if(!drive[id])throw new Error('404');return drive[id];}}};
assert.throws(()=>call('updateRepairStatus','t1',r.repairId,'complete',{files:[{id:'F2'}]}),/ไม่ได้อัปโหลดโดยบัญชีของคุณ/,'cannot attach someone else\'s upload');
call('updateRepairStatus','t1',r.repairId,'complete',{amount:'450',files:[{id:'F1'}]});
row=repair(r.repairId);
assert.strictEqual(row.status,'เสร็จสิ้น');assert.deepStrictEqual(row.afterFiles.map(f=>f.id),['F1'],'after-repair photo stored');assert.deepStrictEqual(row.files,[],'before-photos untouched');
const stored=sheets.Repairs.rows.find(x=>x[0]===r.repairId);
assert.deepStrictEqual(J(H('repairFileIds_')({filesJson:stored[18],afterFilesJson:stored[23]})),['F1'],'orphan sweep and previews see after-repair photos');
const plain=newRepair();call('updateRepairStatus','t1',plain.repairId,'accept',{});call('updateRepairStatus','t1',plain.repairId,'complete',{});
assert.deepStrictEqual(repair(plain.repairId).afterFiles,[],'closing without photos still works');
console.log('REPAIR_ACTIONS_OK');

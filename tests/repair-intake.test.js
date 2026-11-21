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
const people=[['a1','Admin','A','admin@x.co',''],['o1','Officer','A','off@x.co','A'],['o2','Officer','B','offb@x.co','B'],['t1','Technician','ช่างเอ','tech@x.co','A'],['t2','Technician','ช่างบี','techb@x.co','B'],['d1','Director','D','dir@x.co',''],['u1','User','ผู้แจ้ง','user@x.co','A'],['u2','User','ผู้แจ้งบี','userb@x.co','B'],['ux','User','ลาออก','gone@x.co','A']];
const sheets={Users:fakeSheet([['userId','username','fullName','role','email','branch','active'],...people.map(([id,role,name,email,branch])=>[id,id,name,role,email,branch,true])]),
 Sessions:fakeSheet([['tokenHash','userId','expiresAt'],...people.map(([id])=>[tok(id),id,new Date(now+D)])]),
 Repairs:fakeSheet([['repairId','ticketNo','createdAt','updatedAt','reporterId','reporterName','title','categoryId','categoryName','branch','location','details','urgency','status','estimate','approvedAmount','assigneeId','assigneeName','filesJson','historyJson','cancelledAt','assetId','assetLabel','afterFilesJson']]),
 Counters:fakeSheet([['year','lastNumber']]),Categories:fakeSheet([['categoryId','name','active'],['c1','คอม',true]]),Branches:fakeSheet([['branchId','name','active'],['b1','A',true],['b2','B',true]])};
ctx.SpreadsheetApp={openById:()=>({getSheetByName:n=>sheets[n]||null})};
const call=(fn,...a)=>{reset();return J(ctx[fn](...a));};
const newRepair=(branch='A')=>call('createRepair','u1',{title:'จอดับ',location:'ชั้น 2',categoryId:'c1',branch,urgency:'ปกติ'});
sheets.Users.rows[sheets.Users.rows.length-1][6]=false;
const repair=id=>call('getAppData','a1').repairs.find(r=>r.repairId===id);
const job={title:'เครื่องพิมพ์ไม่ออก',location:'ห้อง 204',categoryId:'c1',urgency:'ปกติ'};

mails.length=0;
const own=call('createRepair','u1',{...job,branch:'A'});
assert.strictEqual(repair(own.repairId).reporterId,'u1','users still report their own jobs');
assert.strictEqual(own.reporterNotifications,undefined,'no extra confirmation when users report themselves');

assert.throws(()=>call('createRepair','t1',{...job,reporterId:'u2',channel:'phone'}),/สิทธิ์/,'technicians cannot open jobs');
assert.throws(()=>call('createRepair','d1',{...job,reporterId:'u2',channel:'phone'}),/สิทธิ์/,'directors cannot open jobs');
assert.throws(()=>call('createRepair','o1',{...job,channel:'phone'}),/ผู้แจ้ง/,'staff must pick a reporter');
assert.throws(()=>call('createRepair','o1',{...job,reporterId:'ux',channel:'phone'}),/ผู้แจ้ง/,'an inactive user cannot be the reporter');
assert.throws(()=>call('createRepair','o1',{...job,reporterId:'u2',channel:'fax'}),/ช่องทาง/,'channel must be one of the listed ones');

mails.length=0;
const made=call('createRepair','o1',{...job,reporterId:'u2',channel:'phone'});
const row=repair(made.repairId);
assert.strictEqual(row.reporterId,'u2');assert.strictEqual(row.reporterName,'ผู้แจ้งบี','job belongs to the reporter, not the officer');
assert.strictEqual(row.branch,'B','branch defaults to the reporter\'s branch');
assert.strictEqual(row.status,'รอรับงาน');
assert.deepStrictEqual([row.history[0].by,row.history[0].note],['A','เปิดงานแทนโดย A (โทรศัพท์)'],'history names the officer and the channel');
const toReporter=mails.find(m=>m.to==='userb@x.co');
assert.ok(toReporter&&/เปิดงานแจ้งซ่อมให้คุณแล้ว/.test(toReporter.subject),'reporter gets an "opened for you" email');
assert.ok(made.reporterNotifications.sent===1,'its result is reported to the caller');
assert.ok(mails.some(m=>m.to==='offb@x.co'&&/มีงานแจ้งซ่อมใหม่/.test(m.subject)),'branch staff still get the new-job email');
assert.strictEqual(call('getAppData','u2').repairs.filter(r=>r.repairId===made.repairId).length,1,'the reporter sees the job in their own list');

const byAdmin=call('createRepair','a1',{...job,reporterId:'u1',channel:'walk-in',branch:'B'});
assert.strictEqual(repair(byAdmin.repairId).branch,'B','an explicit branch wins over the reporter\'s');
assert.ok(call('getAppData','o1').reporters.some(r=>r.userId==='u2'),'officers get the reporter list');
assert.ok(!call('getAppData','o1').reporters.some(r=>r.userId==='ux'),'inactive users are not offered');
assert.deepStrictEqual(call('getAppData','t1').reporters,[],'technicians do not');
assert.deepStrictEqual(call('getAppData','u1').reporters,[],'users do not');
console.log('repair-intake ok');

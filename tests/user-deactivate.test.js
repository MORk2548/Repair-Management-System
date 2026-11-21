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
 Counters:fakeSheet([['year','lastNumber']]),Categories:fakeSheet([['categoryId','name','active'],['c1','คอม',true]]),Branches:fakeSheet([['branchId','name','active'],['b1','A',true],['b2','B',true]]),MaintenancePlans:fakeSheet([['planId','assigneeId','active'],['p1','t2',true],['p2','t2',false],['p3','o2',false]])};
ctx.SpreadsheetApp={openById:()=>({getSheetByName:n=>sheets[n]||null})};
const call=(fn,...a)=>{reset();return J(ctx[fn](...a));};
const newRepair=(branch='A')=>call('createRepair','u1',{title:'จอดับ',location:'ชั้น 2',categoryId:'c1',branch,urgency:'ปกติ'});
const active=id=>sheets.Users.rows.find(r=>r[0]===id)[6];
const r=call('createRepair','u1',{title:'จอดับ',location:'ชั้น 2',categoryId:'c1',branch:'A',urgency:'ปกติ'});
call('updateRepairStatus','t1',r.repairId,'accept',{});

assert.throws(()=>call('deleteUser','a1','t1'),e=>e.message.includes('งานกำลังซ่อม 1 งาน ('+r.ticketNo+')'),'job in progress blocks deactivation and is named');
assert.strictEqual(active('t1'),true,'refused account stays active');
assert.throws(()=>call('deleteUser','a1','t2'),/แผน PM 1 แผน/,'an active PM plan blocks it; a paused one does not count');
assert.strictEqual(call('deleteUser','a1','o2'),true,'a paused plan alone does not block');
assert.strictEqual(active('o2'),false);

call('updateRepairStatus','o1',r.repairId,'assign',{assigneeId:'t2'});
assert.strictEqual(call('deleteUser','a1','t1'),true,'deactivation goes through once the job is handed over');
assert.strictEqual(active('t1'),false);
assert.throws(()=>call('deleteUser','a1','t2'),/งานกำลังซ่อม 1 งาน.*และ แผน PM 1 แผน/,'both reasons are listed together');

let released=0;
ctx.LockService={getScriptLock:()=>({tryLock:()=>false,waitLock(){throw new Error('Lock timeout: another process was holding the lock for too long.');},releaseLock(){released++;}})};
const busy=/ระบบกำลังบันทึกรายการอื่นอยู่/;
assert.throws(()=>call('createRepair','u1',{title:'x',location:'y',categoryId:'c1',branch:'A',urgency:'ปกติ'}),busy,'busy lock gives a Thai retry message on create');
assert.throws(()=>call('updateRepairStatus','t2',r.repairId,'complete',{}),busy,'and on status changes');
assert.throws(()=>call('cancelMyRepair','u1',r.repairId),busy,'and on a reporter cancel');
assert.strictEqual(released,0,'a lock that was never taken is not released');

const sources=fs.readdirSync(dir).filter(f=>f.endsWith('.gs')).map(f=>[f,fs.readFileSync(path.join(dir,f),'utf8').replace(/\/\/.*$/gm,'')]);
assert.deepStrictEqual(sources.filter(([,s])=>/\.waitLock\(/.test(s)).map(([f])=>f),[],'every lock goes through scriptLock_ so the timeout message stays Thai');
console.log('user-deactivate ok');

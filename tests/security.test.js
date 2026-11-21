const unq=x=>typeof x==='string'&&x[0]==="'"?x.slice(1):x;
const fs=require('fs'),vm=require('vm'),assert=require('assert'),crypto=require('crypto'),dir=process.argv[2]||require('path').join(__dirname,'..'),D=864e5,now=Date.now();
const raw=[];
function fakeSheet(rows){return{rows,getDataRange:()=>({getValues:()=>rows.map(r=>r.slice())}),getLastColumn:()=>rows[0].length,getLastRow:()=>rows.length,
 getRange:(r,c,nr=1,nc=1)=>({getValues:()=>rows.slice(r-1,r-1+nr).map(x=>x.slice(c-1,c-1+nc)),setValue(v){raw.push(v);rows[r-1][c-1]=unq(v);},setValues(v){v.forEach((x,i)=>{raw.push(...x);rows[r-1+i]=x.map(unq);});},clearContent(){}}),
 appendRow(v){raw.push(...v);rows.push(v.map(unq));},deleteRow(i){rows.splice(i-1,1);}};}
const props={SPREADSHEET_ID:'SS1'},trashed=[];let created=0;
const mkFile=(id,name,ts)=>({id,name,ts,getId:()=>id,getName:()=>name,getDateCreated:()=>new Date(ts),setTrashed(v){if(v)trashed.push(id);}});
const backupFolder={files:Array.from({length:31},(_,i)=>mkFile('old'+i,'old'+i,now-(i+1)*D)),getId:()=>'BF',isTrashed:()=>false,getFiles(){const l=this.files.filter(f=>!trashed.includes(f.id));let i=0;return{hasNext:()=>i<l.length,next:()=>l[i++]};}};
const ctx={CacheService:{getScriptCache:()=>({get:k=>ctx.__c[k]??null,put:(k,v)=>{ctx.__c[k]=v;},remove:k=>{delete ctx.__c[k];}})},__c:{},console:{log(){},error(){}},Date,JSON,String,Number,Error,Object,Set,Map,Math,Array,
 Utilities:{newBlob:s=>({getBytes:()=>[...Buffer.from(String(s))].map(b=>b>127?b-256:b)}),getUuid:()=>crypto.randomUUID(),computeDigest:(_,s)=>[...crypto.createHash('sha256').update(typeof s==='string'?s:Buffer.from(s.map(b=>b&255))).digest()].map(b=>b>127?b-256:b),base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),DigestAlgorithm:{},Charset:{},parseDate:s=>new Date(s+'T00:00:00+07:00'),formatDate:(d,tz,f)=>f==='yyyy'?'2026':'2026-11-19 0200'},
 Session:{getScriptTimeZone:()=>'Asia/Bangkok'},PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]||null,setProperty:(k,v)=>{props[k]=v;}})},LockService:{getScriptLock:()=>({tryLock(){this.waitLock();return true;},waitLock(){},releaseLock(){}})},
 ScriptApp:{getProjectTriggers:()=>[{getUniqueId:()=>'TB',getHandlerFunction:()=>'backupDatabase'}]},
 DriveApp:{getFolderById:id=>{if(id!=='BF')throw new Error('gone');return backupFolder;},createFolder:()=>{created++;return backupFolder;},getFileById:id=>({makeCopy:(name,folder)=>{const f=mkFile('new','name'===name?'':name,now);folder.files.push(f);return f;}})}};
vm.createContext(ctx);['Code.gs','Auth.gs','Repairs.gs','Assets.gs','Maintenance.gs'].forEach(f=>vm.runInContext(fs.readFileSync(dir+'/'+f,'utf8'),ctx));
const H=s=>vm.runInContext(s,ctx),h=(t,s)=>H(`hashToken_('${t}','${s}')`),reset=()=>H('for (const k in rowsCache_) delete rowsCache_[k]');
const sheets={Users:fakeSheet([['userId','username','passwordHash','salt','fullName','role','branch','active'],['u1','user',h('oldpass12','s1'),'s1','U','User','A',true]]),
 Sessions:fakeSheet([['tokenHash','userId','expiresAt'],[h('tokA','session'),'u1',new Date(now+D)],[h('tokB','session'),'u1',new Date(now+D)],[h('tokC','session'),'u1',new Date(now+D)]]),
 Repairs:fakeSheet([['repairId','ticketNo','createdAt','updatedAt','reporterId','reporterName','title','categoryId','categoryName','branch','location','details','urgency','status','estimate','approvedAmount','assigneeId','assigneeName','filesJson','historyJson','cancelledAt','assetId','assetLabel']]),
 Counters:fakeSheet([['year','lastNumber']]),Categories:fakeSheet([['categoryId','name','active'],['c1','คอม',true]]),Branches:fakeSheet([['branchId','name','active'],['b1','A',true]])};
ctx.SpreadsheetApp={openById:()=>({getSheetByName:n=>sheets[n]||null})};

assert.strictEqual(H("toCell_('=IMPORTXML(\"x\")')"),"'=IMPORTXML(\"x\")",'formula text is forced to text');
assert.strictEqual(H("toCell_('0123')"),"'0123",'leading zero kept as text');
assert.strictEqual(H("toCell_('')"),'','empty string untouched');
assert.ok(H("toCell_(5)")===5&&H("toCell_(true)")===true&&H("toCell_(new Date(0)) instanceof Date"),'numbers, booleans, dates untouched');
reset();raw.length=0;
const r=ctx.createRepair('tokA',{title:'=HYPERLINK("http://evil","x")',location:'+66 ห้อง 2',categoryId:'c1',branch:'A',details:'@here 0012',urgency:'ปกติ'});
['=HYPERLINK("http://evil","x")','+66 ห้อง 2','@here 0012'].forEach(v=>assert.ok(raw.includes("'"+v),'written as text: '+v));
assert.ok(!raw.some(v=>typeof v==='string'&&/^[=+@]/.test(v)),'no raw formula-like string reaches the sheet');
reset();const row=ctx.getAppData('tokA').repairs.find(x=>x.repairId===r.repairId);
assert.strictEqual(row.title,'=HYPERLINK("http://evil","x")','reads back exactly as typed');

assert.throws(()=>{reset();ctx.changeMyPassword('tokA','wrongpass','newpass123');},/รหัสผ่านเดิม/,'wrong current password rejected');
assert.throws(()=>{reset();ctx.changeMyPassword('tokA','oldpass12','short');},/8 ตัวอักษร/,'new password length checked');
assert.throws(()=>{reset();ctx.changeMyPassword('tokA','oldpass12','oldpass12');},/ไม่ซ้ำ/,'must differ from old');
reset();const res=JSON.parse(JSON.stringify(ctx.changeMyPassword('tokA','oldpass12','newpass123')));
assert.strictEqual(res.signedOutOtherSessions,2,'other devices signed out');
reset();assert.ok(ctx.getSession('tokA'),'current device stays signed in');
reset();assert.strictEqual(ctx.getSession('tokB'),null,'other device token no longer valid');
reset();assert.throws(()=>ctx.login('user','oldpass12'),/ไม่ถูกต้อง/,'old password stops working');
reset();assert.strictEqual(ctx.login('user','newpass123').user.userId,'u1','new password works');
assert.throws(()=>{reset();ctx.changeMyPassword('nope','a','bbbbbbbb');},/SESSION_EXPIRED/,'requires login');

assert.throws(()=>ctx.backupDatabase(),/trigger/,'backup refuses direct calls');
const b1=JSON.parse(JSON.stringify(ctx.backupDatabase({triggerUid:'TB'})));
assert.strictEqual(created,1,'creates the backup folder when none is recorded');assert.strictEqual(props.BACKUP_FOLDER_ID,'BF');
assert.strictEqual(b1.trashed,2,'32 copies -> newest 30 kept');
assert.ok(trashed.includes('old29')&&trashed.includes('old30')&&!trashed.includes('new'),'oldest copies trashed, new one kept');
ctx.backupDatabase({triggerUid:'TB'});assert.strictEqual(created,1,'reuses the recorded folder');

const stored=sheets.Users.rows[1][2];
assert.ok(/^v2\$1000\$/.test(stored),'changed password stored in the stretched format');
assert.ok(H("verifyPassword_('newpass123',{passwordHash:'"+stored+"',salt:'"+sheets.Users.rows[1][3]+"'})"),'v2 hash verifies');
assert.ok(!H("verifyPassword_('newpass123',{passwordHash:'"+stored.replace('$1000$','$999$')+"',salt:'"+sheets.Users.rows[1][3]+"'})"),'round count is part of the hash');
assert.ok(!H("verifyPassword_('x',{passwordHash:'',salt:'s'})"),'empty stored hash never matches');
for(let i=0;i<5;i++){reset();assert.throws(()=>ctx.login('user','wrong-'+i),/ไม่ถูกต้อง/);}
reset();assert.throws(()=>ctx.login('user','newpass123'),/ล็อก/,'locked after 5 failures even with the right password');
for(let i=0;i<5;i++){reset();assert.throws(()=>ctx.login('ghost','x'+i),/ไม่ถูกต้อง/,'unknown user fails the same way');}
reset();assert.throws(()=>ctx.login('ghost','x'),/ล็อก/,'unknown usernames are locked too, so locks do not reveal which accounts exist');
ctx.__c={};reset();assert.strictEqual(ctx.login('user','newpass123').user.userId,'u1','works again once the lock expires');
reset();assert.throws(()=>ctx.login('user','bad'),/ไม่ถูกต้อง/);reset();ctx.login('user','newpass123');
assert.ok(!('loginfail:user' in ctx.__c),'a successful login clears the failure count');
console.log('SECURITY_OK');

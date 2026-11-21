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
const people=[['a1','Admin','A','admin@x.co',''],['o1','Officer','A','off@x.co','A'],['o2','Officer','B','offb@x.co','B'],['t1','Technician','ช่างเอ','tech@x.co','A'],['t2','Technician','ช่างบี','techb@x.co','B'],['d1','Director','D','dir@x.co',''],['u1','User','ผู้แจ้ง','user@x.co','A'],['u2','User','คนอื่น','other@x.co','A']];
const sheets={Users:fakeSheet([['userId','username','fullName','role','email','branch','active'],...people.map(([id,role,name,email,branch])=>[id,id,name,role,email,branch,true])]),
 Sessions:fakeSheet([['tokenHash','userId','expiresAt'],...people.map(([id])=>[tok(id),id,new Date(now+D)])]),
 Repairs:fakeSheet([['repairId','ticketNo','createdAt','updatedAt','reporterId','reporterName','title','categoryId','categoryName','branch','location','details','urgency','status','estimate','approvedAmount','assigneeId','assigneeName','filesJson','historyJson','cancelledAt','assetId','assetLabel','afterFilesJson']]),
 Counters:fakeSheet([['year','lastNumber']]),Categories:fakeSheet([['categoryId','name','active'],['c1','คอม',true]]),Branches:fakeSheet([['branchId','name','active'],['b1','A',true],['b2','B',true]]),Assets:fakeSheet([['assetId','assetName','brand','model','assetStatus','updatedAt'],['AST-1','PC','Dell','3070','ACTIVE','']])};
ctx.SpreadsheetApp={openById:()=>({getSheetByName:n=>sheets[n]||null})};
const call=(fn,...a)=>{reset();return J(ctx[fn](...a));};
const newRepair=(branch='A')=>call('createRepair','u1',{title:'จอดับ',location:'ชั้น 2',categoryId:'c1',branch,urgency:'ปกติ'});
const view=(id,who='u1')=>call('getAppData',who).repairs.find(r=>r.repairId===id);
const assetStatus=()=>sheets.Assets.rows[1][4];
const respond=(...a)=>call('respondToCompletion','u1',...a);
const make=()=>{const r=call('createRepair','u1',{title:'จอดับ',location:'ชั้น 2',categoryId:'c1',branch:'A',urgency:'ปกติ',assetId:'AST-1'});call('updateRepairStatus','t1',r.repairId,'accept',{});return r.repairId;};
const complete=id=>call('updateRepairStatus','t1',id,'complete',{});

let id=make();
assert.strictEqual(view(id).canRespond,false,'nothing to respond to before completion');
assert.throws(()=>respond(id,'confirm'),/ยืนยันผลไปแล้ว|พ้นกำหนด/,'cannot confirm a job still in progress');
complete(id);
assert.strictEqual(assetStatus(),'ACTIVE','completing frees the asset');
assert.strictEqual(view(id).canRespond,true,'reporter may respond after completion');
assert.throws(()=>call('respondToCompletion','u2',id,'confirm'),/ไม่พบ/,'only the reporter can respond');
assert.throws(()=>call('respondToCompletion','o1',id,'confirm'),/สิทธิ์/,'staff cannot respond for the reporter');
assert.throws(()=>respond(id,'archive'),/ไม่ถูกต้อง/,'unknown actions are refused');
assert.throws(()=>respond(id,'reopen','   '),/อาการ/,'reopening needs a reason');

mails.length=0;
respond(id,'reopen','จอยังดับเป็นพัก ๆ');
let row=view(id);
assert.strictEqual(row.status,'กำลังซ่อม','reopened job goes back to in progress');
assert.strictEqual(row.assigneeId,'t1','with the same technician');
assert.strictEqual(row.history.at(-1).note,'ผู้แจ้งขอเปิดงานใหม่: จอยังดับเป็นพัก ๆ');
assert.strictEqual(row.canRespond,false);
assert.strictEqual(assetStatus(),'REPAIR','asset is under repair again');
const toTech=mails.find(m=>m.to==='tech@x.co');
assert.ok(toTech&&/ผู้แจ้งขอเปิดงานใหม่/.test(toTech.subject)&&toTech.htmlBody.includes('จอยังดับเป็นพัก ๆ'),'technician emailed with the reason');
assert.ok(!mails.some(m=>m.to==='user@x.co'),'reporter is not emailed about their own reopen');

complete(id);
assert.strictEqual(view(id).canRespond,true,'a second completion opens a new window');
mails.length=0;
respond(id,'confirm');
row=view(id);
assert.strictEqual(row.status,'เสร็จสิ้น','confirming keeps the job completed');
assert.ok(row.history.at(-1).confirmed,'confirmation recorded in history');
assert.strictEqual(row.canRespond,false,'no further response after confirming');
assert.strictEqual(mails.length,0,'confirming sends no email');
assert.throws(()=>respond(id,'reopen','อีกแล้ว'),/ยืนยันผลไปแล้ว/,'cannot reopen after confirming');

const late=make();complete(late);
const rr=sheets.Repairs.rows.find(r=>r[0]===late), hcol=sheets.Repairs.rows[0].indexOf('historyJson');
const h=JSON.parse(rr[hcol]);h.at(-1).at=new Date(Date.now()-8*D).toISOString();rr[hcol]=JSON.stringify(h);
assert.strictEqual(view(late).canRespond,false,'window closes seven days after completion');
assert.throws(()=>respond(late,'reopen','ยังเสีย'),/พ้นกำหนด 7 วัน/,'late reopen refused');
h.at(-1).at=new Date(Date.now()-6*D).toISOString();rr[hcol]=JSON.stringify(h);
assert.strictEqual(view(late).canRespond,true,'still open on day six');
console.log('repair-confirm ok');

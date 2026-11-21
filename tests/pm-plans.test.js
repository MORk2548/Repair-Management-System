const unq=x=>typeof x==='string'&&x[0]==="'"?x.slice(1):x;
const fs=require('fs'),vm=require('vm'),assert=require('assert'),crypto=require('crypto'),dir=process.argv[2]||require('path').join(__dirname,'..'),D=864e5,now=Date.now();
function fakeSheet(rows){return{rows,getDataRange:()=>({getValues:()=>rows.map(r=>r.slice())}),getLastColumn:()=>rows[0].length,getLastRow:()=>rows.length,
 getRange:(r,c,nr=1,nc=1)=>({getValues:()=>rows.slice(r-1,r-1+nr).map(x=>x.slice(c-1,c-1+nc)),setValue(v){rows[r-1][c-1]=unq(v);},setValues(v){v.forEach((x,i)=>rows[r-1+i]=x.map(unq));}}),appendRow(v){rows.push(v.map(unq));}};}
const ctx={CacheService:{getScriptCache:()=>({get:k=>ctx.__c[k]??null,put:(k,v)=>{ctx.__c[k]=v;},remove:k=>{delete ctx.__c[k];}})},__c:{},console,Date,JSON,String,Number,Error,Object,Set,Map,Math,Array,
 Utilities:{newBlob:s=>({getBytes:()=>[...Buffer.from(String(s))].map(b=>b>127?b-256:b)}),getUuid:()=>crypto.randomUUID(),computeDigest:(_,s)=>[...crypto.createHash('sha256').update(typeof s==='string'?s:Buffer.from(s.map(b=>b&255))).digest()].map(b=>b>127?b-256:b),base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),DigestAlgorithm:{},Charset:{},parseDate:s=>new Date(s+'T00:00:00+07:00'),formatDate:d=>new Date(d.getTime()+7*36e5).toISOString().slice(0,10)},
 Session:{getScriptTimeZone:()=>'Asia/Bangkok'},PropertiesService:{getScriptProperties:()=>({getProperty:()=>'X'})},LockService:{getScriptLock:()=>({tryLock(){this.waitLock();return true;},waitLock(){},releaseLock(){}})}};
vm.createContext(ctx);['Code.gs','Auth.gs','Repairs.gs','Assets.gs','Maintenance.gs'].forEach(f=>vm.runInContext(fs.readFileSync(dir+'/'+f,'utf8'),ctx));
const J=v=>JSON.parse(JSON.stringify(v)), occ=(...a)=>vm.runInContext('pmOccurrence_',ctx)(...a), between=(...a)=>J(vm.runInContext('pmOccurrencesBetween_',ctx)(...a)), next=(...a)=>vm.runInContext('pmNextDue_',ctx)(...a);

assert.strictEqual(occ('2026-01-31','month',1,1),'2026-02-28','month end clamps');
assert.strictEqual(occ('2026-01-31','month',1,2),'2026-03-31','clamp does not drift: back to 31st');
assert.strictEqual(occ('2024-01-31','month',1,1),'2024-02-29','leap year');
assert.strictEqual(occ('2026-11-15','month',3,1),'2027-02-15','crosses year');
assert.strictEqual(occ('2026-11-19','week',2,3),'2026-12-31','weekly step');
assert.deepStrictEqual(between('2026-11-01','week',1,'2026-11-10','2026-11-30'),['2026-11-15','2026-11-22','2026-11-29']);
assert.deepStrictEqual(between('2026-12-01','day',1,'2026-11-01','2026-12-02'),['2026-12-01','2026-12-02'],'nothing before start');
assert.strictEqual(next('2026-01-31','month',1,'2026-11-19'),'2026-11-30','next due from today');
assert.strictEqual(next('2026-11-19','day',7,'2026-11-19'),'2026-11-19','due today counts');
// Brute-force reference over many random schedules and long ranges.
const ymd=t=>new Date(t).toISOString().slice(0,10);
for(let i=0;i<3000;i++){
  const unit=['day','week','month'][i%3], every=1+(i*7)%13, start=ymd(Date.UTC(2020,0,1)+((i*37)%2000)*D), from=ymd(Date.UTC(2020,0,1)+((i*91)%3000)*D), to=ymd(Date.parse(from)+((i*13)%400)*D);
  const ref=[];for(let k=0;;k++){const d=occ(start,unit,every,k);if(d>to)break;if(d>=from)ref.push(d);}
  assert.deepStrictEqual(between(start,unit,every,from,to),ref,`between matches brute force for ${start} ${unit}x${every} ${from}..${to}`);
}

const h=t=>vm.runInContext(`hashToken_('${t}','session')`,ctx);
const assetHeaders=vm.runInContext("['assetId',...ASSET_FIELDS,'assetStatus','createdAt','updatedAt']",ctx);
const asset=(id,status)=>assetHeaders.map(k=>({assetId:id,assetName:'pc'+id,assetType:'Desktop PC',assetStatus:status})[k]??'');
const sheets={Users:fakeSheet([['userId','username','fullName','role','active'],['a1','admin','Admin A','Admin',true],['t1','tech','Tech T','Technician',true],['t2','tech2','Tech Two','Technician',true],['u1','user','U','User',true],['d1','dir','D','Director',true]]),
 Sessions:fakeSheet([['tokenHash','userId','expiresAt'],...['a1','t1','t2','u1','d1'].map(id=>[h(id),id,new Date(now+D)])]),
 Assets:fakeSheet([assetHeaders,asset('AST-00001','ACTIVE'),asset('AST-00002','DISPOSED')]),
 CheckTypes:fakeSheet([['checkTypeId','name','itemsJson','active','createdAt']]),MaintenancePlans:fakeSheet([['planId','assetId','checkTypeId','assigneeId','unit','every','startDate','note','active','createdAt','updatedAt']])};
ctx.SpreadsheetApp={openById:()=>({getSheetByName:n=>sheets[n]})};
const reset=()=>vm.runInContext('for (const k in rowsCache_) delete rowsCache_[k]',ctx);
const call=(fn,...a)=>{reset();return ctx[fn](...a);};

assert.throws(()=>call('saveCheckType','t1',{name:'x',items:['a']}),/สิทธิ์/,'only Admin manages check types');
assert.throws(()=>call('saveCheckType','a1',{name:'x',items:[]}),/รายการตรวจ/,'needs at least one item');
const ct=call('saveCheckType','a1',{name:'Backup',items:[' สำรองข้อมูล ','','ทดสอบเปิดไฟล์']}).checkTypeId;
assert.throws(()=>call('saveCheckType','a1',{name:'backup',items:['a']}),/ชื่อนี้แล้ว/,'names unique ignoring case');
let data=J(call('listPmData','a1'));
assert.deepStrictEqual(data.checkTypes[0].items,['สำรองข้อมูล','ทดสอบเปิดไฟล์'],'items trimmed, blanks dropped');

const base={assetId:'AST-00001',checkTypeId:ct,assigneeId:'t1',unit:'month',every:'1',startDate:'2026-01-31'};
assert.throws(()=>call('savePlan','a1',{...base,assetId:'AST-00002'}),/ทรัพย์สิน/,'disposed asset rejected');
assert.throws(()=>call('savePlan','a1',{...base,assigneeId:'u1'}),/ผู้รับผิดชอบ/,'assignee must be staff');
assert.throws(()=>call('savePlan','a1',{...base,every:'0'}),/ความถี่/,'every >= 1');
assert.throws(()=>call('savePlan','a1',{...base,unit:'year'}),/หน่วย/,'unit validated');
const p1=call('savePlan','a1',{...base,every:1}).planId;
assert.throws(()=>call('savePlan','a1',{...base,every:1,assigneeId:'t2'}),/แผนประเภทเดียวกัน/,'no duplicate active plan for asset+type');
data=J(call('listPmData','a1'));let p=data.plans[0];
assert.strictEqual(p.startDate,'2026-01-31','start date round-trips in script timezone');
assert.ok(p.nextDue>=data.today&&p.nextDue.slice(8)>='28','next due computed with month-end rule');
assert.strictEqual(p.assigneeName,'Tech T');assert.strictEqual(p.checkTypeName,'Backup');assert.ok(p.assetLabel.startsWith('AST-00001'));
assert.throws(()=>call('saveCheckType','a1',{checkTypeId:ct,name:'Backup',items:['a'],active:false}),/แผนที่ใช้งาน/,'cannot retire a type with active plans');
call('savePlan','a1',{...base,planId:p1,every:2,unit:'week',active:false});
data=J(call('listPmData','a1'));p=data.plans[0];
assert.strictEqual(p.active,false);assert.strictEqual(p.nextDue,'','paused plan has no next due');assert.strictEqual(p.every,2);
call('savePlan','a1',{...base,assigneeId:'t2',every:1});
assert.strictEqual(J(call('listPmData','t1')).plans.length,1,'technician sees only own plans');
assert.strictEqual(J(call('listPmData','t2')).plans.length,1);
assert.strictEqual(J(call('listPmData','d1')).plans.length,2,'director sees all');
assert.throws(()=>call('listPmData','u1'),/สิทธิ์/,'User cannot view PM');
console.log('PM_OK');

const unq=x=>typeof x==='string'&&x[0]==="'"?x.slice(1):x;
const fs=require('fs'),vm=require('vm'),assert=require('assert'),crypto=require('crypto'),dir=process.argv[2]||require('path').join(__dirname,'..'),D=864e5;
function fakeSheet(rows){return{rows,getDataRange:()=>({getValues:()=>rows.map(r=>r.slice())}),getLastColumn:()=>rows[0].length,getLastRow:()=>rows.length,
 getRange:(r,c,nr=1,nc=1)=>({getValues:()=>rows.slice(r-1,r-1+nr).map(x=>x.slice(c-1,c-1+nc)),setValue(v){rows[r-1][c-1]=unq(v);},setValues(v){v.forEach((x,i)=>rows[r-1+i]=x.map(unq));}}),appendRow(v){rows.push(v.map(unq));}};}
const FIXED=Date.parse('2026-11-19T10:00:00+07:00'),RealDate=Date;
class FakeDate extends RealDate{constructor(...a){super(...(a.length?a:[FIXED]));}static now(){return FIXED;}}
const mails=[],triggers=[{getUniqueId:()=>'T7',getHandlerFunction:()=>'notifyOverduePm'}];
const ctx={CacheService:{getScriptCache:()=>({get:k=>ctx.__c[k]??null,put:(k,v)=>{ctx.__c[k]=v;},remove:k=>{delete ctx.__c[k];}})},__c:{},console:{log(){},error(){}},Date:FakeDate,JSON,String,Number,Error,Object,Set,Map,Math,Array,
 Utilities:{newBlob:s=>({getBytes:()=>[...Buffer.from(String(s))].map(b=>b>127?b-256:b)}),getUuid:()=>crypto.randomUUID(),computeDigest:(_,s)=>[...crypto.createHash('sha256').update(typeof s==='string'?s:Buffer.from(s.map(b=>b&255))).digest()].map(b=>b>127?b-256:b),base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),DigestAlgorithm:{},Charset:{},parseDate:s=>new RealDate((s.length===10?s+'T00:00:00':s.replace(' ','T'))+'+07:00'),formatDate:(d,tz,f)=>f==='yyyy'?'2026':new RealDate(d.getTime()+7*36e5).toISOString().slice(0,10)},
 Session:{getScriptTimeZone:()=>'Asia/Bangkok'},PropertiesService:{getScriptProperties:()=>({getProperty:()=>'X'})},LockService:{getScriptLock:()=>({tryLock(){this.waitLock();return true;},waitLock(){},releaseLock(){}})},
 MailApp:{sendEmail:m=>mails.push(m),getRemainingDailyQuota:()=>100},ScriptApp:{getService:()=>({getUrl:()=>'https://app'}),getProjectTriggers:()=>triggers}};
vm.createContext(ctx);['Code.gs','Auth.gs','Repairs.gs','Assets.gs','Maintenance.gs'].forEach(f=>vm.runInContext(fs.readFileSync(dir+'/'+f,'utf8'),ctx));
const h=t=>vm.runInContext(`hashToken_('${t}','session')`,ctx),J=v=>JSON.parse(JSON.stringify(v)),bkk=s=>new RealDate(s+'T00:00:00+07:00');
const H=s=>vm.runInContext(s,ctx);
const assetHeaders=H("['assetId',...ASSET_FIELDS,'assetStatus','createdAt','updatedAt']");
const repairHeaders=['repairId','ticketNo','createdAt','updatedAt','reporterId','reporterName','title','categoryId','categoryName','branch','location','details','urgency','status','estimate','approvedAmount','assigneeId','assigneeName','filesJson','historyJson','cancelledAt','assetId','assetLabel'];
const sheets={Users:fakeSheet([['userId','username','fullName','role','branch','email','active'],['a1','admin','Admin','Admin','A','admin@x.co',true],['t1','tech','ช่างเอ','Technician','A','tech@x.co',true],['t2','tech2','ช่างบี','Technician','A','',true],['d1','dir','D','Director','A','',true]]),
 Sessions:fakeSheet([['tokenHash','userId','expiresAt'],...['a1','t1','t2','d1'].map(id=>[h(id),id,new RealDate(FIXED+D)])]),
 Repairs:fakeSheet([repairHeaders]),Counters:fakeSheet([['year','lastNumber']]),Categories:fakeSheet([['categoryId','name','active'],['c1','คอมพิวเตอร์',true]]),Branches:fakeSheet([['branchId','name','active'],['b1','A',true]]),
 Assets:fakeSheet([assetHeaders,assetHeaders.map(k=>({assetId:'AST-00001',assetName:'front01',assetType:'Desktop PC',brand:'Dell',model:'3070',branch:'A',location:'ชั้น 2',assetStatus:'ACTIVE'})[k]??'')]),
 CheckTypes:fakeSheet([['checkTypeId','name','itemsJson','active'],['ct1','ตรวจเดือน','["ทำความสะอาด","ตรวจดิสก์","อัปเดต"]',true]]),
 MaintenancePlans:fakeSheet([['planId','assetId','checkTypeId','assigneeId','unit','every','startDate','active'],['p1','AST-00001','ct1','t1','week',1,bkk('2026-11-02'),true],['p2','AST-00001','ct1','t2','day',1,bkk('2026-11-18'),true]]),
 Inspections:fakeSheet([['inspectionId','planId','dueDate','assetId','checkTypeId','result','itemsJson','note','inspectedBy','inspectedByName','inspectedAt','repairId','repairTicketNo']])};
ctx.SpreadsheetApp={openById:()=>({getSheetByName:n=>sheets[n]||null})};
const call=(fn,...a)=>{H('for (const k in rowsCache_) delete rowsCache_[k]');return J(ctx[fn](...a));};

// p1: weekly from 2 Nov (t1). p2: daily from 18 Nov (t2). Today is 19 Nov 2026.
call('recordInspection','t1',{planId:'p1',dueDate:'2026-11-09',results:[true,true,true]});
call('recordInspection','t1',{planId:'p1',dueDate:'2026-11-16',results:[true,false,true]});
call('recordInspection','t1',{planId:'p1',dueDate:'2026-11-23',results:[true,true,true]});
call('recordInspection','t2',{planId:'p2',dueDate:'2026-11-19',results:[true,true,true]});
const lateId=sheets.Inspections.rows.findIndex(r=>r[1]==='p1'&&H("scriptYmd_")(r[2])==='2026-11-09');
sheets.Inspections.rows[lateId][10]=new RealDate(bkk('2026-11-11').getTime()+5*3600e3);

assert.throws(()=>call('getPmReport','t1','2026-11-01','2026-11-30'),/สิทธิ์/,'technicians cannot run reports');
assert.throws(()=>call('getPmReport','a1','2025-01-01','2026-11-30'),/1 ปี/,'range capped at a year');
let rep=call('getPmReport','d1','2026-11-01','2026-11-30');
assert.strictEqual(rep.until,'2026-11-19','rounds after today are excluded');
const key=r=>r.planId+':'+r.dueDate+':'+r.status+':'+r.result+':'+r.onTime;
assert.deepStrictEqual(rep.rows.map(key).sort(),['p1:2026-11-02:overdue::false','p1:2026-11-09:done:PASS:false','p1:2026-11-16:done:FAIL:false','p2:2026-11-18:overdue::false','p2:2026-11-19:done:PASS:true'].sort(),'statuses, results and on-time flags');
assert.ok(!rep.rows.some(r=>r.dueDate==='2026-11-23'),'early-recorded future round not counted yet');
assert.ok(rep.rows.every(r=>!('assigneeEmail' in r)&&!('items' in r)),'report rows are trimmed');
assert.strictEqual(rep.rows[0].assetBranch,'A');

sheets.MaintenancePlans.rows[2][7]=false;
rep=call('getPmReport','a1','2026-11-01','2026-11-30');
assert.deepStrictEqual(rep.rows.filter(r=>r.planId==='p2').map(key),['p2:2026-11-19:done:PASS:true'],'paused plan keeps recorded rounds only');
assert.ok(!call('getCalendarData','a1','2026-11-01','2026-11-30').pm.some(o=>o.planId==='p2'),'calendar still hides paused plans');
assert.deepStrictEqual(call('getPmReport','a1','2026-12-01','2026-12-31').rows,[],'future-only range is empty');
console.log('REPORT_OK');

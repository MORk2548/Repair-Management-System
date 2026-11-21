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

assert.throws(()=>call('recordInspection','d1',{planId:'p1',dueDate:'2026-11-16',results:[true,true,true]}),/สิทธิ์/,'director cannot record');
assert.throws(()=>call('recordInspection','t2',{planId:'p1',dueDate:'2026-11-16',results:[true,true,true]}),/แผนนี้/,'technician cannot record another tech plan');
assert.throws(()=>call('recordInspection','t1',{planId:'p1',dueDate:'2026-11-17',results:[true,true,true]}),/รอบของแผน/,'date must be an occurrence');
assert.throws(()=>call('recordInspection','t1',{planId:'p1',dueDate:'2026-11-30',results:[true,true,true]}),/ล่วงหน้า/,'more than 7 days early rejected');
assert.throws(()=>call('recordInspection','t1',{planId:'p1',dueDate:'2026-11-16',results:[true,true]}),/ไม่ครบ/,'one result per checklist item');
let r=call('recordInspection','t1',{planId:'p1',dueDate:'2026-11-16',results:[true,true,true],note:'ok'});
assert.strictEqual(r.result,'PASS');assert.strictEqual(r.repairId,'');
assert.throws(()=>call('recordInspection','a1',{planId:'p1',dueDate:'2026-11-16',results:[true,true,true]}),/บันทึกผลไปแล้ว/,'one result per occurrence');
assert.strictEqual(call('recordInspection','t1',{planId:'p1',dueDate:'2026-11-23',results:[true,true,true]}).result,'PASS','4 days early is allowed');

assert.throws(()=>call('recordInspection','t1',{planId:'p1',dueDate:'2026-11-09',results:[true,false,true],createRepair:true,repairTitle:'',categoryId:'c1'}),/อาการ/,'repair needs a title');
r=call('recordInspection','t1',{planId:'p1',dueDate:'2026-11-09',results:[true,false,'yes'],note:'ดิสก์เต็ม',createRepair:true,repairTitle:'ดิสก์ใกล้เต็ม',categoryId:'c1'});
assert.strictEqual(r.result,'FAIL','any failed item fails; non-true counts as failed');
assert.ok(r.ticketNo.startsWith('RE-69/'),'repair ticket issued');
const repair=call('getAppData','a1').repairs.find(x=>x.repairId===r.repairId);
assert.strictEqual(repair.assetId,'AST-00001');assert.strictEqual(repair.location,'ชั้น 2');assert.strictEqual(repair.reporterName,'ช่างเอ');assert.strictEqual(repair.status,'รอรับงาน');
assert.ok(repair.details.includes('- ตรวจดิสก์')&&repair.details.includes('- อัปเดต')&&!repair.details.includes('- ทำความสะอาด'),'details list only failed items');
assert.strictEqual(repair.history[0].note,'สร้างจากผลตรวจ PM');
const failOnly=call('recordInspection','t1',{planId:'p1',dueDate:'2026-11-02',results:[false,true,true],createRepair:false});
assert.strictEqual(failOnly.repairId,'','fail without repair request opens nothing');

const cal=call('getCalendarData','a1','2026-11-01','2026-11-30').pm.filter(o=>o.planId==='p1');
assert.deepStrictEqual(cal.map(o=>o.dueDate+':'+o.status+':'+(o.inspection?o.inspection.result:'')),['2026-11-02:done:FAIL','2026-11-09:done:FAIL','2026-11-16:done:PASS','2026-11-23:done:PASS','2026-11-30:upcoming:'],'calendar reflects recorded results');
const nov9=cal.find(o=>o.dueDate==='2026-11-09').inspection;
assert.strictEqual(nov9.repairTicketNo,r.ticketNo);assert.strictEqual(nov9.inspectedByName,'ช่างเอ');assert.deepStrictEqual(nov9.items.map(i=>i.ok),[true,false,false]);
assert.ok(!('assigneeEmail' in cal[0]),'emails are not sent to the browser');

assert.throws(()=>ctx.notifyOverduePm(),/trigger/,'reminder refuses direct calls');
assert.throws(()=>ctx.notifyOverduePm({triggerUid:'nope'}),/trigger/);
mails.length=0;H('for (const k in rowsCache_) delete rowsCache_[k]');
const sent=J(ctx.notifyOverduePm({triggerUid:'T7'}));
assert.deepStrictEqual(sent,{sent:0,missing:1,skipped:0},'p1 all done; p2 tech has no email');
sheets.Users.rows[3][5]='tech2@x.co';H('for (const k in rowsCache_) delete rowsCache_[k]');
assert.deepStrictEqual(J(ctx.notifyOverduePm({triggerUid:'T7'})),{sent:1,missing:0,skipped:0});
assert.strictEqual(mails[0].to,'tech2@x.co');assert.match(mails[0].subject,/2 รายการ/,'18 Nov overdue + 19 Nov today');
assert.ok(mails[0].htmlBody.includes('เกินกำหนด')&&mails[0].htmlBody.includes('(วันนี้)'));
console.log('INSPECT_OK');

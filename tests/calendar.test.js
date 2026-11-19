const fs=require('fs'),vm=require('vm'),assert=require('assert'),crypto=require('crypto'),dir=process.argv[2]||require('path').join(__dirname,'..'),D=864e5;
function fakeSheet(rows){return{rows,getDataRange:()=>({getValues:()=>rows.map(r=>r.slice())}),getLastColumn:()=>rows[0].length,getLastRow:()=>rows.length};}
const FIXED=Date.parse('2026-11-19T10:00:00+07:00'),RealDate=Date;
class FakeDate extends RealDate{constructor(...a){super(...(a.length?a:[FIXED]));}static now(){return FIXED;}}
const ctx={CacheService:{getScriptCache:()=>({get:k=>ctx.__c[k]??null,put:(k,v)=>{ctx.__c[k]=v;},remove:k=>{delete ctx.__c[k];}})},__c:{},console,Date:FakeDate,JSON,String,Number,Error,Object,Set,Map,Math,Array,
 Utilities:{newBlob:s=>({getBytes:()=>[...Buffer.from(String(s))].map(b=>b>127?b-256:b)}),computeDigest:(_,s)=>[...crypto.createHash('sha256').update(typeof s==='string'?s:Buffer.from(s.map(b=>b&255))).digest()].map(b=>b>127?b-256:b),base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),DigestAlgorithm:{},Charset:{},parseDate:s=>new RealDate(s.replace(' ','T')+'+07:00'),formatDate:d=>new RealDate(d.getTime()+7*36e5).toISOString().slice(0,10)},
 Session:{getScriptTimeZone:()=>'Asia/Bangkok'},PropertiesService:{getScriptProperties:()=>({getProperty:()=>'X'})}};
vm.createContext(ctx);['Code.gs','Auth.gs','Repairs.gs','Assets.gs','Maintenance.gs'].forEach(f=>vm.runInContext(fs.readFileSync(dir+'/'+f,'utf8'),ctx));
const h=t=>vm.runInContext(`hashToken_('${t}','session')`,ctx), J=v=>JSON.parse(JSON.stringify(v)), bkk=s=>new RealDate(s+'T00:00:00+07:00');
const assetHeaders=vm.runInContext("['assetId',...ASSET_FIELDS,'assetStatus','createdAt','updatedAt']",ctx);
const asset=(id,status,w)=>assetHeaders.map(k=>({assetId:id,assetName:'pc'+id,assetType:'Desktop PC',assetStatus:status,warrantyExpire:w||''})[k]??'');
const base={Users:fakeSheet([['userId','username','fullName','role','active'],['a1','admin','Admin','Admin',true],['t1','tech','ช่างเอ','Technician',true],['u1','user','U','User',true]]),
 Sessions:fakeSheet([['tokenHash','userId','expiresAt'],...['a1','t1','u1'].map(id=>[h(id),id,new RealDate(FIXED+D)])]),
 Repairs:fakeSheet([['repairId','status','reporterId','createdAt','updatedAt','branch','filesJson','historyJson'],['r1','รอรับงาน','u1',bkk('2026-11-10'),bkk('2026-11-10'),'A','','']])};
let sheets;ctx.SpreadsheetApp={openById:()=>({getSheetByName:n=>sheets[n]||null})};
const call=(...a)=>{vm.runInContext('for (const k in rowsCache_) delete rowsCache_[k]',ctx);return J(ctx.getCalendarData(...a));};

sheets={...base};
let data=call('a1','2026-11-01','2026-11-30');
assert.deepStrictEqual([data.repairs.length,data.pm.length,data.warranties.length],[1,0,0],'works before setup created asset and PM sheets');

sheets={...base,
 Assets:fakeSheet([assetHeaders,asset('AST-00001','ACTIVE','2026-11-25'),asset('AST-00002','DISPOSED','2026-11-26'),asset('AST-00003','ACTIVE','2027-03-01')]),
 CheckTypes:fakeSheet([['checkTypeId','name','itemsJson','active'],['ct1','ตรวจเดือน','["ทำความสะอาด","อัปเดต"]',true]]),
 MaintenancePlans:fakeSheet([['planId','assetId','checkTypeId','assigneeId','unit','every','startDate','active'],['p1','AST-00001','ct1','t1','week',1,bkk('2026-11-02'),true],['p2','AST-00003','ct1','a1','month',1,bkk('2026-10-31'),true],['p3','AST-00003','ct1','t1','day',1,bkk('2026-11-01'),false]]),
 Inspections:fakeSheet([['inspectionId','planId','dueDate','result'],['i1','p1',bkk('2026-11-09'),'PASS']])};
data=call('a1','2026-11-01','2026-11-30');
const p1=data.pm.filter(x=>x.planId==='p1').map(x=>x.dueDate+':'+x.status);
assert.deepStrictEqual(p1,['2026-11-02:overdue','2026-11-09:done','2026-11-16:overdue','2026-11-23:upcoming','2026-11-30:upcoming'],'status from inspections and today');
assert.deepStrictEqual(data.pm.filter(x=>x.planId==='p2').map(x=>x.dueDate),['2026-11-30'],'monthly from 31 Oct clamps to 30 Nov');
assert.ok(!data.pm.some(x=>x.planId==='p3'),'paused plans hidden');
const sample=data.pm.find(x=>x.planId==='p1');
assert.strictEqual(sample.assigneeName,'ช่างเอ');assert.ok(!('items' in sample),'items are not repeated per occurrence');assert.deepStrictEqual(data.checkItems[sample.checkTypeId],['ทำความสะอาด','อัปเดต'],'each check list sent once');assert.ok(sample.assetLabel.startsWith('AST-00001'));
assert.strictEqual(data.pm.find(x=>x.status==='done').inspection.inspectionId,'i1');
assert.deepStrictEqual(data.warranties.map(w=>w.assetId+':'+w.date),['AST-00001:2026-11-25'],'warranty in range, disposed excluded');
assert.strictEqual(data.today,'2026-11-19');
assert.ok(call('t1','2026-11-01','2026-11-30').pm.every(x=>x.assigneeId==='t1'),'technician sees own PM only');
assert.throws(()=>call('u1','2026-11-01','2026-11-30'),/สิทธิ์/,'User has no calendar');
assert.throws(()=>call('a1','2026-01-01','2026-12-31'),/ไม่เกิน/,'range capped');
assert.throws(()=>call('a1','2026-11-30','2026-11-01'),/ช่วงวันที่/,'reversed range rejected');
console.log('CAL5_OK');

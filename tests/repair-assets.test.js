const unq=x=>typeof x==='string'&&x[0]==="'"?x.slice(1):x;
const fs=require('fs'),vm=require('vm'),assert=require('assert'),crypto=require('crypto'),dir=process.argv[2]||require('path').join(__dirname,'..'),D=864e5,now=Date.now();
function fakeSheet(rows){return{rows,getDataRange:()=>({getValues:()=>rows.map(r=>r.slice())}),getLastColumn:()=>rows[0].length,getLastRow:()=>rows.length,
 getRange:(r,c,nr=1,nc=1)=>({getValues:()=>rows.slice(r-1,r-1+nr).map(x=>x.slice(c-1,c-1+nc)),setValue(v){rows[r-1][c-1]=unq(v);},setValues(v){v.forEach((x,i)=>rows[r-1+i]=x.map(unq));}}),appendRow(v){rows.push(v.map(unq));}};}
const ctx={CacheService:{getScriptCache:()=>({get:k=>ctx.__c[k]??null,put:(k,v)=>{ctx.__c[k]=v;},remove:k=>{delete ctx.__c[k];}})},__c:{},console:{log(){},error(){}},Date,JSON,String,Number,Error,Object,Set,Map,Math,Array,
 Utilities:{newBlob:s=>({getBytes:()=>[...Buffer.from(String(s))].map(b=>b>127?b-256:b)}),getUuid:()=>crypto.randomUUID(),computeDigest:(_,s)=>[...crypto.createHash('sha256').update(typeof s==='string'?s:Buffer.from(s.map(b=>b&255))).digest()].map(b=>b>127?b-256:b),base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),DigestAlgorithm:{},Charset:{},parseDate:s=>new Date(s+'T00:00:00+07:00'),formatDate:(d,tz,f)=>f==='yyyy'?'2026':new Date(d.getTime()+7*36e5).toISOString().slice(0,10)},
 Session:{getScriptTimeZone:()=>'Asia/Bangkok'},PropertiesService:{getScriptProperties:()=>({getProperty:()=>'X'})},LockService:{getScriptLock:()=>({tryLock(){this.waitLock();return true;},waitLock(){},releaseLock(){}})}};
vm.createContext(ctx);['Code.gs','Auth.gs','Repairs.gs','Assets.gs'].forEach(f=>vm.runInContext(fs.readFileSync(dir+'/'+f,'utf8'),ctx));
const h=t=>vm.runInContext(`hashToken_('${t}','session')`,ctx), J=v=>JSON.parse(JSON.stringify(v));
const repairHeaders=vm.runInContext("['repairId','ticketNo','createdAt','updatedAt','reporterId','reporterName','title','categoryId','categoryName','branch','location','details','urgency','status','estimate','approvedAmount','assigneeId','assigneeName','filesJson','historyJson','cancelledAt','assetId','assetLabel']",ctx);
const assetHeaders=vm.runInContext("['assetId',...ASSET_FIELDS,'assetStatus','createdAt','updatedAt']",ctx);
const asset=(id,name,status)=>assetHeaders.map(k=>({assetId:id,assetName:name,assetType:'Desktop PC',brand:'Dell',model:'OptiPlex 3070',serialNo:'S'+id,assetStatus:status,location:'ชั้น 1'})[k]??'');
const sheets={Users:fakeSheet([['userId','username','fullName','role','branch','active','email'],['u1','user','U','User','A',true,''],['t1','tech','T','Technician','A',true,''],['u2','other','O','User','A',true,'']]),
 Sessions:fakeSheet([['tokenHash','userId','expiresAt'],...['u1','t1','u2'].map(id=>[h(id),id,new Date(now+D)])]),
 Repairs:fakeSheet([repairHeaders]),Categories:fakeSheet([['categoryId','name','active'],['c1','คอมพิวเตอร์',true]]),Branches:fakeSheet([['branchId','name','active'],['b1','A',true]]),Counters:fakeSheet([['year','lastNumber']]),
 Assets:fakeSheet([assetHeaders,asset('AST-00001','front01','ACTIVE'),asset('AST-00002','old','DISPOSED'),asset('AST-00003','broken','DEFECT')]),AssetTypes:fakeSheet([['typeId','name','active'],['1','Desktop PC',true]])};
ctx.SpreadsheetApp={openById:()=>({getSheetByName:n=>sheets[n]})};
const reset=()=>vm.runInContext('for (const k in rowsCache_) delete rowsCache_[k]',ctx);
const status=id=>{reset();return ctx.listAssets('t1').assets.find(a=>a.assetId===id).assetStatus;};
const create=(tok,extra)=>{reset();return ctx.createRepair(tok,{title:'จอดับ',location:'ชั้น 1',categoryId:'c1',branch:'A',urgency:'ปกติ',...extra});};

reset();const lookup=J(ctx.lookupAssets('u1'));
assert.deepStrictEqual(lookup.map(a=>a.assetId),['AST-00001','AST-00003'],'User can look up assets; disposed hidden');
assert.ok(!('note' in lookup[0])&&!('purchaseDate' in lookup[0]),'lookup exposes picker fields only');

const r1=create('u1',{assetId:'AST-00001'});reset();
let row=ctx.getAppData('u1').repairs.find(r=>r.repairId===r1.repairId);
assert.strictEqual(row.assetId,'AST-00001');assert.strictEqual(row.assetLabel,'AST-00001 · front01 (Dell OptiPlex 3070)','label snapshot stored');
assert.throws(()=>create('u1',{assetId:'AST-00002'}),/ไม่พบอุปกรณ์/,'disposed asset rejected');
assert.throws(()=>create('u1',{assetId:'AST-99999'}),/ไม่พบอุปกรณ์/,'unknown asset rejected');
const plain=create('u1',{});reset();
assert.strictEqual(ctx.getAppData('u1').repairs.find(r=>r.repairId===plain.repairId).assetId,'','repair without asset still works');

assert.strictEqual(status('AST-00001'),'ACTIVE','waiting job does not change asset');
reset();ctx.updateRepairStatus('t1',r1.repairId,'accept',{});
assert.strictEqual(status('AST-00001'),'REPAIR','accept marks asset REPAIR');
const r2=create('u2',{assetId:'AST-00001'});reset();ctx.updateRepairStatus('t1',r2.repairId,'accept',{});
reset();ctx.updateRepairStatus('t1',r1.repairId,'complete',{amount:'100'});
assert.strictEqual(status('AST-00001'),'REPAIR','still REPAIR while another job on it is in progress');
reset();ctx.updateRepairStatus('t1',r2.repairId,'complete',{});
assert.strictEqual(status('AST-00001'),'ACTIVE','last job closed returns asset to ACTIVE');

const r3=create('u1',{assetId:'AST-00003'});reset();ctx.updateRepairStatus('t1',r3.repairId,'accept',{});
assert.strictEqual(status('AST-00003'),'DEFECT','manual DEFECT is never overwritten');

reset();const hist=J(ctx.getAssetHistory('t1','AST-00001'));
assert.deepStrictEqual(hist.map(r=>r.repairId).sort(),[r1.repairId,r2.repairId].sort(),'history lists every repair on the asset');
assert.ok(Array.isArray(hist[0].history)&&!('historyJson' in hist[0]),'history uses compact repair shape');
assert.throws(()=>ctx.getAssetHistory('u1','AST-00001'),/สิทธิ์/,'User cannot read asset history');
console.log('PHASE3_OK');

const unq=x=>typeof x==='string'&&x[0]==="'"?x.slice(1):x;
const fs=require('fs'),vm=require('vm'),assert=require('assert'),crypto=require('crypto'),dir=process.argv[2]||require('path').join(__dirname,'..'),D=864e5,now=Date.now();
function fakeSheet(rows){const g=()=>rows.length;return{rows,getDataRange:()=>({getValues:()=>rows.map(r=>r.slice())}),getLastColumn:()=>rows[0].length,getLastRow:g,
 getRange:(r,c,nr=1,nc=1)=>({getValues:()=>rows.slice(r-1,r-1+nr).map(x=>x.slice(c-1,c-1+nc)),setValue(v){rows[r-1][c-1]=unq(v);},setValues(v){v.forEach((x,i)=>rows[r-1+i]=x.map(unq));}}),appendRow(v){rows.push(v.map(unq));}};}
const ctx={CacheService:{getScriptCache:()=>({get:k=>ctx.__c[k]??null,put:(k,v)=>{ctx.__c[k]=v;},remove:k=>{delete ctx.__c[k];}})},__c:{},console,Date,JSON,String,Number,Error,Object,Set,Math,
 Utilities:{newBlob:s=>({getBytes:()=>[...Buffer.from(String(s))].map(b=>b>127?b-256:b)}),getUuid:()=>crypto.randomUUID(),computeDigest:(_,s)=>[...crypto.createHash('sha256').update(typeof s==='string'?s:Buffer.from(s.map(b=>b&255))).digest()].map(b=>b>127?b-256:b),base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),DigestAlgorithm:{},Charset:{},
  parseDate:(s)=>new Date(s+'T00:00:00+07:00'),formatDate:(d)=>new Date(d.getTime()+7*36e5).toISOString().slice(0,10)},
 Session:{getScriptTimeZone:()=>'Asia/Bangkok'},PropertiesService:{getScriptProperties:()=>({getProperty:()=>'X'})},LockService:{getScriptLock:()=>({tryLock(){this.waitLock();return true;},waitLock(){ctx.locks++;},releaseLock(){ctx.locks--;}})},locks:0};
vm.createContext(ctx);['Code.gs','Auth.gs','Repairs.gs','Assets.gs'].forEach(f=>vm.runInContext(fs.readFileSync(dir+'/'+f,'utf8'),ctx));
const h=t=>vm.runInContext(`hashToken_('${t}','session')`,ctx);
const assetHeaders=vm.runInContext("['assetId',...ASSET_FIELDS,'assetStatus','createdAt','updatedAt']",ctx);
const sheets={Users:fakeSheet([['userId','username','fullName','role','active'],['a1','admin','A','Admin',true],['t1','tech','T','Technician',true],['d1','dir','D','Director',true],['u1','user','U','User',true]]),
 Sessions:fakeSheet([['tokenHash','userId','expiresAt'],...['a1','t1','d1','u1'].map(id=>[h(id),id,new Date(now+D)])]),
 Assets:fakeSheet([assetHeaders]),AssetTypes:fakeSheet([['typeId','name','active','createdAt'],['1','Desktop PC',true,''],['2','Monitor',true,''],['3','Old',false,'']])};
ctx.SpreadsheetApp={openById:()=>({getSheetByName:n=>sheets[n]})};
const fresh=()=>vm.runInContext("for (const k in rowsCache_) delete rowsCache_[k]",ctx);
const list=tok=>{fresh();return ctx.listAssets(tok).assets;};

assert.deepStrictEqual(JSON.parse(JSON.stringify(ctx.listAssets('d1').types)),['Desktop PC','Monitor'],'inactive types hidden');
assert.throws(()=>ctx.listAssets('u1'),/สิทธิ์/,'User cannot view register');
assert.throws(()=>ctx.saveAsset('d1',{assetName:'x',assetType:'Monitor'}),/สิทธิ์/,'Director cannot save');

const a=ctx.saveAsset('a1',{assetName:'front01',assetType:'desktop pc',brand:'Dell',model:'OptiPlex 3070',serialNo:'CJ21R33',warrantyExpire:'2027-01-31'});
assert.strictEqual(a.assetId,'AST-00001','first id');
let rec=list('a1')[0];
assert.strictEqual(rec.assetType,'Desktop PC','type normalized to registered name');assert.strictEqual(rec.assetStatus,'ACTIVE');
assert.ok(rec.warrantyExpire.startsWith('2027-01-30T17'),'date stored as Bangkok midnight');
assert.throws(()=>ctx.saveAsset('a1',{assetName:'dup',assetType:'Monitor',serialNo:'cj21r33'}),/S\/N/,'serial unique, case-insensitive');
assert.throws(()=>ctx.saveAsset('a1',{assetName:'x',assetType:'Printer'}),/ไม่มีในระบบ/,'unknown type rejected');
assert.throws(()=>ctx.saveAsset('a1',{assetName:'x',assetType:'Monitor',purchaseDate:'31/01/2025'}),/วันที่/,'bad date rejected');
assert.strictEqual(ctx.saveAsset('t1',{assetName:'lcd',assetType:'Monitor'}).assetId,'AST-00002','technician can register; ids increment');

ctx.saveAsset('t1',{assetId:'AST-00001',assetName:'HACK',serialNo:'ZZZ',location:'ชั้น 2',currentUser:'พี่มนัส',assetStatus:'DISPOSED'});
rec=list('a1').find(x=>x.assetId==='AST-00001');
assert.strictEqual(rec.assetName,'front01','technician cannot rename');assert.strictEqual(rec.serialNo,'CJ21R33','technician cannot change serial');
assert.strictEqual(rec.assetStatus,'ACTIVE','technician cannot change status');assert.strictEqual(rec.location,'ชั้น 2','technician updates location');
assert.ok(rec.warrantyExpire.startsWith('2027-01-30T17'),'untouched date survives technician edit');
ctx.saveAsset('a1',{assetId:'AST-00001',assetName:'front01',assetType:'Desktop PC',serialNo:'CJ21R33',location:'ชั้น 3',assetStatus:'DEFECT'});
rec=list('a1').find(x=>x.assetId==='AST-00001');
assert.strictEqual(rec.assetStatus,'DEFECT','admin sets status');assert.strictEqual(rec.location,'ชั้น 3');
assert.throws(()=>ctx.saveAsset('a1',{assetId:'AST-00001',assetName:'x',assetType:'Monitor',assetStatus:'GONE'}),/สถานะ/,'bad status rejected');

assert.throws(()=>ctx.importAssets('t1',[{}]),/สิทธิ์/,'technician cannot import');
const rows=[{assetName:'front02',assetType:'Desktop PC',serialNo:'CMY6R33'},{assetName:'front02 จอ',assetType:'Monitor',serialNo:'6CM4172JM2'},{assetName:'dup in file',assetType:'Monitor',serialNo:'6cm4172jm2'},{assetName:'',assetType:'Monitor'},{assetName:'existing',assetType:'Desktop PC',serialNo:'CJ21R33'},{assetName:'no serial',assetType:'Monitor',serialNo:''}];
let r=ctx.importAssets('a1',rows);
assert.strictEqual(r.added,3,'valid rows added');
assert.deepStrictEqual(JSON.parse(JSON.stringify(r.skipped.map(s=>s.line))),[4,5,6],'skipped rows report CSV line numbers');
assert.deepStrictEqual(JSON.parse(JSON.stringify(list('a1').map(x=>x.assetId))),['AST-00001','AST-00002','AST-00003','AST-00004','AST-00005'],'import continues numbering');
assert.strictEqual(sheets.Assets.rows[3][assetHeaders.indexOf('assetName')],'front02','columns written in header order');
r=ctx.importAssets('a1',rows);
assert.strictEqual(r.added,0,'re-import of same serials adds nothing');
assert.strictEqual(ctx.locks,0,'locks released');
console.log('ASSETS_OK');

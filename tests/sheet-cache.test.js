const unq=x=>typeof x==='string'&&x[0]==="'"?x.slice(1):x;
const fs=require('fs'),vm=require('vm'),assert=require('assert'),crypto=require('crypto'),dir=process.argv[2]||require('path').join(__dirname,'..');
let reads={},opens=0;
function fakeSheet(name,rows){const g=()=>rows.length;return{rows,getDataRange:()=>({getValues:()=>{reads[name]=(reads[name]||0)+1;return rows.map(r=>r.slice());}}),getLastColumn:()=>rows[0].length,getLastRow:g,
 getRange:(r,c,nr=1,nc=1)=>({getValues:()=>rows.slice(r-1,r-1+nr).map(x=>x.slice(c-1,c-1+nc)),setValue(v){rows[r-1][c-1]=unq(v);},clearContent(){},setValues(){}}),appendRow(v){rows.push(v.map(unq));},deleteRow(i){rows.splice(i-1,1);}};}
const run=src=>{const ctx={CacheService:{getScriptCache:()=>({get:k=>ctx.__c[k]??null,put:(k,v)=>{ctx.__c[k]=v;},remove:k=>{delete ctx.__c[k];}})},__c:{},console,Date,JSON,String,Number,Error,Object,Set,Map,
 Utilities:{newBlob:s=>({getBytes:()=>[...Buffer.from(String(s))].map(b=>b>127?b-256:b)}),getUuid:()=>crypto.randomUUID(),computeDigest:(_,s)=>[...crypto.createHash('sha256').update(typeof s==='string'?s:Buffer.from(s.map(b=>b&255))).digest()].map(b=>b>127?b-256:b),base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),DigestAlgorithm:{},Charset:{}},
 LockService:{getScriptLock:()=>({tryLock(){this.waitLock();return true;},waitLock(){},releaseLock(){}})},PropertiesService:{getScriptProperties:()=>({getProperty:()=>'X'})}};
 vm.createContext(ctx);['Code.gs','Auth.gs','Repairs.gs','Assets.gs'].forEach(f=>vm.runInContext(fs.readFileSync(dir+'/'+f,'utf8'),ctx));return ctx;};
const token='tok',now=Date.now();
const mk=()=>{const ctx=run();const h=vm.runInContext(`hashToken_('tok','session')`,ctx);const sheets={
 Users:fakeSheet('Users',[['userId','username','fullName','email','role','department','branch','position','active'],['a1','admin','Admin','','Admin','','B1','',true]]),
 Sessions:fakeSheet('Sessions',[['tokenHash','userId','expiresAt'],[h,'a1',new Date(now+864e5)]]),
 Repairs:fakeSheet('Repairs',[['repairId','status','reporterId','filesJson','historyJson','historyNote'],['r1','รอรับงาน','u9','[{"id":"f1"}]','[{"status":"รอรับงาน"}]','x']]),
 Categories:fakeSheet('Categories',[['categoryId','name','active'],['c1','ไฟฟ้า',true]]),Branches:fakeSheet('Branches',[['branchId','name','active'],['b1','B1',true]])};
 ctx.SpreadsheetApp={openById:()=>{opens++;return{getSheetByName:n=>sheets[n]};}};return{ctx,sheets};};
let {ctx,sheets}=mk();reads={};opens=0;
const data=ctx.getAppData(token);
console.log('reads per getAppData (admin):',JSON.stringify(reads),'openById:',opens);
assert.strictEqual(opens,1,'spreadsheet opened once per request');
Object.entries(reads).forEach(([k,v])=>assert.strictEqual(v,1,k+' read once per request'));
const r=data.repairs[0];
assert.ok(!('filesJson' in r)&&!('historyJson' in r),'raw JSON columns dropped from payload');
assert.deepStrictEqual(r.files,[{id:'f1'}],'parsed files kept');assert.strictEqual(r.history[0].status,'รอรับงาน','parsed history kept');
assert.strictEqual(r.historyNote,'x','other columns untouched');
assert.strictEqual(data.users.length,1,'admin user list still returned');
({ctx,sheets}=mk());
ctx.rows_('repairs');sheets.Repairs.rows[1][1]='ยกเลิก';
assert.strictEqual(ctx.rows_('repairs')[0].status,'รอรับงาน','plain read served from cache');
assert.throws(()=>ctx.updateRepairStatus(token,'r1','accept',{}),/สถานะรายการเปลี่ยนไปแล้ว/,'locked read sees the other request\'s write');
({ctx,sheets}=mk());
const a=ctx.rows_('categories');a[0].name='mutated';
assert.strictEqual(ctx.rows_('categories')[0].name,'ไฟฟ้า','callers cannot mutate the cache');
ctx.saveCategory(token,{name:'ประปา',color:'#000000',icon:'fa-faucet'});
assert.strictEqual(ctx.rows_('categories').length,2,'append invalidates cache');
ctx.deleteCategory(token,'c1');
assert.strictEqual(ctx.rows_('categories').find(c=>c.categoryId==='c1').active,false,'update invalidates cache');
console.log('CACHE_OK');

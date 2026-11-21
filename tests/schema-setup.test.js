const unq=x=>typeof x==='string'&&x[0]==="'"?x.slice(1):x;
const fs=require('fs'),vm=require('vm'),assert=require('assert'),crypto=require('crypto'),path=require('path'),dir=process.argv[2]||path.join(__dirname,'..'),D=864e5;
const style={setFontWeight(){return style;},setBackground(){return style;},setFontColor(){return style;}};
function fakeSheet(rows){return{rows,getDataRange:()=>({getValues:()=>rows.map(r=>r.slice())}),getLastColumn:()=>rows.length?rows[0].length:0,getLastRow:()=>rows.length,setFrozenRows(){},
 getRange:(r,c,nr=1,nc=1)=>({getValues:()=>rows.slice(r-1,r-1+nr).map(x=>x.slice(c-1,c-1+nc)),setValue(v){rows[r-1][c-1]=unq(v);},setValues(v){v.forEach((x,i)=>{const row=rows[r-1+i];x.forEach((y,j)=>row[c-1+j]=unq(y));});return style;},...style}),
 appendRow(v){rows.push(v.map(unq));},deleteRow(i){rows.splice(i-1,1);}};}
const props={SPREADSHEET_ID:'ss',UPLOAD_FOLDER_ID:'f1'},cache={},triggers=[],logs=[];
const ctx={console:{log:s=>logs.push(String(s)),error(){}},Date,JSON,String,Number,Error,Object,Set,Map,Math,Array,
 CacheService:{getScriptCache:()=>({get:k=>cache[k]??null,put:(k,v)=>{cache[k]=v;},remove:k=>{delete cache[k];}})},
 Utilities:{getUuid:()=>crypto.randomUUID(),computeDigest:(_,s)=>[...crypto.createHash('sha256').update(typeof s==='string'?s:Buffer.from(s.map(b=>b&255))).digest()],newBlob:s=>({getBytes:()=>[...Buffer.from(s)]}),base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),DigestAlgorithm:{},Charset:{}},
 Session:{getScriptTimeZone:()=>'Asia/Bangkok'},PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]??null,setProperty:(k,v)=>{props[k]=v;}})},
 LockService:{getScriptLock:()=>({tryLock(){this.waitLock();return true;},waitLock(){},releaseLock(){}})},MailApp:{getRemainingDailyQuota:()=>100},DriveApp:{createFolder:()=>({getId:()=>'f2'})},
 ScriptApp:{getProjectTriggers:()=>triggers,newTrigger:h=>({timeBased:()=>({everyDays:()=>({atHour:()=>({create:()=>triggers.push({getHandlerFunction:()=>h})})})})})}};
vm.createContext(ctx);['Code.gs','Auth.gs','Repairs.gs','Assets.gs','Maintenance.gs','DriveUpload.gs'].forEach(f=>vm.runInContext(fs.readFileSync(path.join(dir,f),'utf8'),ctx));
const H=s=>vm.runInContext(s,ctx),tok=id=>H(`hashToken_('${id}','session')`),J=v=>JSON.parse(JSON.stringify(v)),reset=()=>H('for (const k in rowsCache_) delete rowsCache_[k]; spreadsheet_ = null');
const sheets={},ss={getSheetByName:n=>sheets[n]||null,insertSheet:n=>sheets[n]=fakeSheet([]),getId:()=>'ss',getUrl:()=>'https://sheet'};
ctx.SpreadsheetApp={openById:()=>ss};
const fullHeaders=key=>H('schema_()').find(([k])=>k===key)[1];
for(const [key,headers] of H('schema_()'))if(key!=='plans')sheets[H(`APP.sheets.${key}`)]=fakeSheet([headers.filter(h=>h!=='afterFilesJson')]);
const userRow=(id,role)=>fullHeaders('users').map(h=>({userId:id,username:id,fullName:id,role,active:true}[h]??''));
sheets.Users.rows.push(userRow('a1','Admin'),userRow('o1','Officer'));
sheets.Sessions.rows.push([tok('a1'),'a1',new Date(Date.now()+D)],[tok('o1'),'o1',new Date(Date.now()+D)]);
const oldJob=sheets.Repairs.rows[0].map(h=>({repairId:'r1',title:'จอดับ',status:'รอรับงาน',filesJson:'[]',historyJson:'[]'}[h]??''));
sheets.Repairs.rows.push(oldJob.slice());
const appData=id=>{reset();return J(ctx.getAppData(id));};

const problems=appData('a1').schema;
assert.deepStrictEqual(problems.find(p=>p.sheet==='Repairs'),{sheet:'Repairs',missingSheet:false,columns:['afterFilesJson']},'missing column reported to admin');
assert.ok(problems.some(p=>p.sheet==='MaintenancePlans'&&p.missingSheet),'missing sheet reported to admin');
assert.deepStrictEqual(appData('o1').schema,[],'non-admins do not get schema problems');
assert.strictEqual(cache.schemaOk,undefined,'a broken schema is never cached as clean');

assert.strictEqual(typeof ctx.setup,'function','editor-runnable setup exists');
reset();assert.strictEqual(ctx.setup(),undefined,'setup returns nothing to a web caller');
assert.deepStrictEqual(appData('a1').schema,[],'setup clears every problem');
const head=sheets.Repairs.rows[0];
assert.strictEqual(head.at(-1),'afterFilesJson','new column appended at the end');
assert.strictEqual(sheets.Repairs.rows[1][head.indexOf('repairId')],'r1','existing rows keep their data');
assert.deepStrictEqual(triggers.map(t=>t.getHandlerFunction()).sort(),['backupDatabase','cleanupOrphanUploads','notifyOverduePm'],'daily triggers installed');
assert.strictEqual(cache.schemaOk,'1','clean schema cached');

reset();ctx.setup();
assert.strictEqual(sheets.Repairs.rows[0].length,head.length,'rerun adds no duplicate columns');
assert.strictEqual(triggers.length,3,'rerun adds no duplicate triggers');

sheets.Users.rows.length=1;props.UPLOAD_FOLDER_ID='f1';logs.length=0;
reset();assert.strictEqual(ctx.setup(),undefined,'first-admin password is not returned to the caller');
assert.ok(logs.some(l=>/initialAdmin.*password/.test(l)),'first-admin password goes to the owner log');
console.log('schema-setup ok');

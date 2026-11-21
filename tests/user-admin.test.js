const unq=x=>typeof x==='string'&&x[0]==="'"?x.slice(1):x;
const fs=require('fs'),vm=require('vm'),assert=require('assert'),crypto=require('crypto'),path=require('path'),dir=process.argv[2]||path.join(__dirname,'..'),D=864e5;
function fakeSheet(rows){return{rows,getDataRange:()=>({getValues:()=>rows.map(r=>r.slice())}),getLastColumn:()=>rows[0].length,getLastRow:()=>rows.length,
 getRange:(r,c,nr=1,nc=1)=>({getValues:()=>rows.slice(r-1,r-1+nr).map(x=>x.slice(c-1,c-1+nc)),setValue(v){rows[r-1][c-1]=unq(v);}}),appendRow(v){rows.push(v.map(unq));},deleteRow(i){rows.splice(i-1,1);}};}
const ctx={console,Date,JSON,String,Number,Error,Object,Set,Map,Math,Array,locks:0,
 CacheService:{getScriptCache:()=>({get:()=>null,put(){},remove(){}})},
 Utilities:{getUuid:()=>crypto.randomUUID(),newBlob:s=>({getBytes:()=>[...Buffer.from(String(s))]}),computeDigest:(_,s)=>[...crypto.createHash('sha256').update(typeof s==='string'?s:Buffer.from(s.map(b=>b&255))).digest()],base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),DigestAlgorithm:{},Charset:{}},
 Session:{getScriptTimeZone:()=>'Asia/Bangkok'},PropertiesService:{getScriptProperties:()=>({getProperty:()=>'X'})},
 LockService:{getScriptLock:()=>({tryLock(){this.waitLock();return true;},waitLock(){ctx.locks++;},releaseLock(){ctx.locks--;}})}};
vm.createContext(ctx);['Code.gs','Auth.gs','Repairs.gs'].forEach(f=>vm.runInContext(fs.readFileSync(path.join(dir,f),'utf8'),ctx));
const H=s=>vm.runInContext(s,ctx),tok=t=>H(`hashToken_('${t}','session')`);
const user=(id,role,active=true)=>[id,id,'x','s',id,'',role,'','','',active];
const sheets={Users:fakeSheet([['userId','username','passwordHash','salt','fullName','email','role','department','branch','position','active'],user('adm1','Admin'),user('usr1','User'),user('adm3','Admin',false)]),
 Sessions:fakeSheet([['tokenHash','userId','expiresAt'],...[['a1-now','adm1'],['a1-phone','adm1'],['u1-pc','usr1'],['u1-phone','usr1']].map(([t,u])=>[tok(t),u,new Date(Date.now()+D)])]),
 Branches:fakeSheet([['branchId','name','active']])};
ctx.SpreadsheetApp={openById:()=>({getSheetByName:n=>sheets[n]||null})};
const call=(fn,...a)=>{H('for (const k in rowsCache_) delete rowsCache_[k]');return JSON.parse(JSON.stringify(ctx[fn](...a)));};
const alive=t=>{H('for (const k in rowsCache_) delete rowsCache_[k]');return !!ctx.getSession(t);};
const edit=(id,role,extra={})=>call('saveUser','a1-now',{userId:id,username:id,fullName:id,role,...extra});

assert.strictEqual(edit('usr1','User').signedOutSessions,0,'editing without a password keeps sessions');
assert.ok(alive('u1-pc')&&alive('u1-phone'));
assert.strictEqual(edit('usr1','User',{password:'newpass123'}).signedOutSessions,2,'password reset signs the user out everywhere');
assert.ok(!alive('u1-pc')&&!alive('u1-phone'),'old tokens no longer work after a reset');
assert.strictEqual(edit('adm1','Admin',{password:'newpass456'}).signedOutSessions,1,'resetting your own password signs out your other devices');
assert.ok(alive('a1-now')&&!alive('a1-phone'),'the admin doing the reset stays signed in');

assert.throws(()=>edit('adm1','Officer'),/อย่างน้อย 1 คน/,'the last active admin cannot be demoted; an inactive admin does not count');
assert.strictEqual(sheets.Users.rows[1][6],'Admin','role unchanged after the refusal');
call('saveUser','a1-now',{username:'adm2',fullName:'adm2',role:'Admin',password:'secondadmin1'});
edit('adm1','Officer');
assert.strictEqual(sheets.Users.rows[1][6],'Officer','demotion allowed once another active admin exists');
assert.strictEqual(ctx.locks,0,'lock released after every save, including the refused one');
console.log('user-admin ok');

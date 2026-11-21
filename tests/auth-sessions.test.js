const unq=x=>typeof x==='string'&&x[0]==="'"?x.slice(1):x;
const fs=require('fs'),vm=require('vm'),assert=require('assert'),crypto=require('crypto'),dir=process.argv[2]||require('path').join(__dirname,'..');
function fakeSheet(rows){const g=()=>{let n=rows.length;while(n>1&&rows[n-1].every(v=>v===''))n--;return n;};return{rows,
 getDataRange:()=>({getValues:()=>rows.slice(0,g()).map(r=>r.slice())}),getLastColumn:()=>rows[0].length,getLastRow:g,
 getRange:(r,c,nr=1,nc=1)=>({getValues:()=>rows.slice(r-1,r-1+nr).map(x=>x.slice(c-1,c-1+nc)),clearContent(){for(let i=0;i<nr;i++)rows[r-1+i]=rows[0].map(()=>'');},setValues(v){v.forEach((x,i)=>rows[r-1+i]=x.map(unq));},setValue(v){rows[r-1][c-1]=unq(v);}}),
 appendRow(v){rows.splice(g(),0,v.map(unq));},deleteRow(i){rows.splice(i-1,1);}};}
const D=864e5,now=Date.now(),hdr=['tokenHash','userId','expiresAt'];
const ctx={CacheService:{getScriptCache:()=>({get:k=>ctx.__c[k]??null,put:(k,v)=>{ctx.__c[k]=v;},remove:k=>{delete ctx.__c[k];}})},__c:{},console,Date,JSON,String,Number,Error,Object,
 Utilities:{newBlob:s=>({getBytes:()=>[...Buffer.from(String(s))].map(b=>b>127?b-256:b)}),getUuid:()=>crypto.randomUUID(),computeDigest:(_,s)=>[...crypto.createHash('sha256').update(typeof s==='string'?s:Buffer.from(s.map(b=>b&255))).digest()].map(b=>b>127?b-256:b),base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),DigestAlgorithm:{},Charset:{}},
 LockService:{getScriptLock:()=>({tryLock(){this.waitLock();return true;},waitLock(){ctx.locks++;},releaseLock(){ctx.locks--;}})},locks:0};
vm.createContext(ctx);['Code.gs','Auth.gs'].forEach(f=>vm.runInContext(fs.readFileSync(dir+'/'+f,'utf8'),ctx));
const salt='s',users=[['userId','username','passwordHash','salt','fullName','email','role','department','branch','position','active','createdAt'],['u1','a',vm.runInContext(`hashToken_('pw12345678','s')`,ctx),salt,'A','','User','','','',true,'']];
const sessions=fakeSheet([hdr,['old1','u1',new Date(now-D)],['live','u1',new Date(now+D)],['old2','u1',new Date(now-2*D)],['bad','u1','not a date']]);
const sheets={users:fakeSheet(users),sessions};ctx.sheet_=k=>sheets[k];
const res=ctx.login('a','pw12345678',false);
assert.ok(String(sheets.users.rows[1][2]).startsWith('v2$1000$'),'legacy single-pass hash upgraded on successful login');
const left=sessions.getDataRange().getValues().slice(1).map(r=>r[0]);
assert.strictEqual(left.length,2,'expired and invalid rows pruned, new session added');
assert.ok(left.includes('live'),'unexpired session kept');
assert.strictEqual(ctx.getSession(res.token).userId,'u1','new token resolves to the user');
assert.strictEqual(ctx.locks,0,'lock released after login');
ctx.logout(res.token);
assert.deepStrictEqual(sessions.getDataRange().getValues().slice(1).map(r=>r[0]),['live'],'logout removes only its own row');
assert.strictEqual(ctx.getSession(res.token),null,'logged-out token rejected');
assert.strictEqual(vm.runInContext('pruneExpiredSessions_()',ctx),0,'nothing to prune is a no-op');
console.log('SESSIONS_OK');

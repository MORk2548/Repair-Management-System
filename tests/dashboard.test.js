process.env.TZ='Asia/Bangkok';
const fs=require('fs'),vm=require('vm'),assert=require('assert'),crypto=require('crypto'),path=require('path'),dir=process.argv[2]||path.join(__dirname,'..'),H7=7*36e5;
const fmt=(d,f)=>{const s=new Date(d.getTime()+H7).toISOString();return f==='yyyy-MM'?s.slice(0,7):f==='MMM yy'?['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'][Number(s.slice(5,7))-1]+' '+s.slice(2,4):s.slice(0,10);};
const fakeSheet=rows=>({getDataRange:()=>({getValues:()=>rows.map(r=>r.slice())})});
const ctx={console,Date,JSON,String,Number,Error,Object,Set,Map,Math,Array,CacheService:{getScriptCache:()=>({get:()=>null,put(){},remove(){}})},
 Utilities:{computeDigest:(_,s)=>[...crypto.createHash('sha256').update(s).digest()],base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),DigestAlgorithm:{},Charset:{},formatDate:(d,tz,f)=>fmt(d,f),parseDate:s=>new Date(s.replace(' ','T')+'+07:00')},
 Session:{getScriptTimeZone:()=>'Asia/Bangkok'},PropertiesService:{getScriptProperties:()=>({getProperty:()=>'X'})}};
vm.createContext(ctx);['Code.gs','Auth.gs','Repairs.gs','Assets.gs','Maintenance.gs','DriveUpload.gs'].forEach(f=>vm.runInContext(fs.readFileSync(path.join(dir,f),'utf8'),ctx));
const tok=id=>vm.runInContext(`hashToken_('${id}','session')`,ctx);
const n=new Date(Date.now()+H7),thisMonth=Date.UTC(n.getUTCFullYear(),n.getUTCMonth(),1)-H7,sixAgo=Date.UTC(n.getUTCFullYear(),n.getUTCMonth()-5,1)-H7;
const job=(id,reporter,t)=>[id,reporter,typeof t==='number'?new Date(t):t,'รอรับงาน','c1'];
const sheets={Users:fakeSheet([['userId','role','active'],['a1','Admin',true],['u1','User',true]]),Sessions:fakeSheet([['tokenHash','userId','expiresAt'],[tok('a1'),'a1',new Date(Date.now()+864e5)],[tok('u1'),'u1',new Date(Date.now()+864e5)]]),
 Categories:fakeSheet([['categoryId','name','active'],['c1','คอม',true]]),
 Repairs:fakeSheet([['repairId','reporterId','createdAt','status','categoryId'],job('r1','u1',thisMonth-1000),job('r2','u1',thisMonth),job('r3','u2',thisMonth+5000),job('r4','u1',sixAgo),job('r5','u1',sixAgo-1000),job('r6','u1','not a date')])};
ctx.SpreadsheetApp={openById:()=>({getSheetByName:n=>sheets[n]||null})};
const dash=id=>{vm.runInContext('for (const k in rowsCache_) delete rowsCache_[k]',ctx);return JSON.parse(JSON.stringify(ctx.getDashboard(id)));};
const admin=dash('a1').monthly;
assert.strictEqual(admin.length,6,'six months');
assert.strictEqual(admin[5].label,fmt(new Date(),'MMM yy'),'last bucket is this month');
assert.strictEqual(admin[5].count,2,'a job at 00:00 on the 1st, Bangkok time, counts in the new month');
assert.strictEqual(admin[4].count,1,'a job one second before midnight stays in the previous month');
assert.strictEqual(admin[0].count,1,'oldest bucket starts exactly six months back; earlier jobs and bad dates are left out');
assert.strictEqual(admin.reduce((s,m)=>s+m.count,0),4);
assert.deepStrictEqual(dash('u1').monthly.map(m=>m.count),[1,0,0,0,1,1],'users see only their own jobs');
console.log('dashboard ok');

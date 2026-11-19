const fs=require('fs'),vm=require('vm'),assert=require('assert'),crypto=require('crypto'),dir=process.argv[2]||require('path').join(__dirname,'..'),D=864e5,now=Date.now();
const sheet=rows=>({getDataRange:()=>({getValues:()=>rows.map(r=>r.slice())})});
const ctx={CacheService:{getScriptCache:()=>({get:k=>ctx.__c[k]??null,put:(k,v)=>{ctx.__c[k]=v;},remove:k=>{delete ctx.__c[k];}})},__c:{},console,Date,JSON,String,Number,Error,Object,Set,
 Utilities:{newBlob:s=>({getBytes:()=>[...Buffer.from(String(s))].map(b=>b>127?b-256:b)}),getUuid:()=>crypto.randomUUID(),computeDigest:(_,s)=>[...crypto.createHash('sha256').update(typeof s==='string'?s:Buffer.from(s.map(b=>b&255))).digest()].map(b=>b>127?b-256:b),base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),DigestAlgorithm:{},Charset:{},parseDate:(s,tz,f)=>{assert.strictEqual(tz,'Asia/Bangkok');return new Date(s.replace(' ','T')+'+07:00');}},
 Session:{getScriptTimeZone:()=>'Asia/Bangkok'},PropertiesService:{getScriptProperties:()=>({getProperty:()=>'X'})}};
vm.createContext(ctx);['Code.gs','Auth.gs','Repairs.gs'].forEach(f=>vm.runInContext(fs.readFileSync(dir+'/'+f,'utf8'),ctx));
const h=t=>vm.runInContext(`hashToken_('${t}','session')`,ctx), d=ms=>new Date(now-ms);
const R=[['repairId','status','reporterId','createdAt','updatedAt','branch','filesJson','historyJson'],
 ['openOld','รอรับงาน','u1',d(400*D),d(400*D),'A','',''],
 ['doneRecent','เสร็จสิ้น','u1',d(100*D),d(10*D),'A','',''],
 ['doneOld','เสร็จสิ้น','u2',d(300*D),d(200*D),'B','',''],
 ['cancelOld','ยกเลิก','u1',d(200*D),d(95*D),'A','',''],
 ['jan1','เสร็จสิ้น','u2',new Date('2026-01-01T00:30:00+07:00'),d(200*D),'B','',''],
 ['dec31','เสร็จสิ้น','u2',new Date('2025-12-31T23:30:00+07:00'),d(200*D),'B','','']];
const sheets={Repairs:sheet(R),Users:sheet([['userId','username','fullName','role','active'],['s1','staff','S','Officer',true],['u1','user','U','User',true]]),
 Sessions:sheet([['tokenHash','userId','expiresAt'],[h('ts'),'s1',new Date(now+D)],[h('tu'),'u1',new Date(now+D)]]),Categories:sheet([['categoryId','name','active']]),Branches:sheet([['branchId','name','active']])};
ctx.SpreadsheetApp={openById:()=>({getSheetByName:n=>sheets[n]})};
const ids=l=>l.map(r=>r.repairId).sort();
const staff=ctx.getAppData('ts');
assert.deepStrictEqual(ids(staff.repairs),['doneRecent','openOld'],'open jobs always sent, closed only within 90 days of update');
assert.strictEqual(staff.olderCount,4,'hidden count reported');assert.strictEqual(staff.recentDays,90);
assert.deepStrictEqual(ids(ctx.listRepairs('ts','','')),ids(R.slice(1).map(r=>({repairId:r[0]}))),'empty bounds return everything');
assert.deepStrictEqual(ids(ctx.listRepairs('ts','2026-01-01','2026-01-01')),['jan1'],'day bounds use Bangkok time, not UTC');
assert.deepStrictEqual(ids(ctx.listRepairs('ts','2025-12-31','2025-12-31')),['dec31'],'end of day inclusive');
assert.ok(!('filesJson' in ctx.listRepairs('ts','','')[0]),'listRepairs uses same compact shape');
const user=ctx.getAppData('tu');
assert.deepStrictEqual(ids(user.repairs),['doneRecent','openOld'],'user sees own recent jobs');assert.strictEqual(user.olderCount,1,'user hidden count is own jobs only');
assert.deepStrictEqual(ids(ctx.listRepairs('tu','','')),['cancelOld','doneRecent','openOld'],'user listRepairs never returns other people\'s jobs');
assert.throws(()=>ctx.listRepairs('ts','2026/01/01',''),/รูปแบบวันที่/,'bad date rejected');
assert.throws(()=>ctx.listRepairs('nope','',''),/SESSION_EXPIRED/,'requires login');
console.log('WINDOW_OK');

const fs=require('fs'),vm=require('vm'),assert=require('assert'),dir=process.argv[2]||require('path').join(__dirname,'..'),H=36e5,now=Date.now();
const files=[{id:'orphanOld',t:now-48*H},{id:'usedOld',t:now-48*H},{id:'orphanNew',t:now-2*H},{id:'alreadyTrashed',t:now-48*H,trashed:true},...Array.from({length:3},(_,i)=>({id:'bulk'+i,t:now-30*H}))];
const triggers=[];let lists=0;
const ctx={console:{log(){}},Date,JSON,String,Number,Error,Object,Set,
 PropertiesService:{getScriptProperties:()=>({getProperty:k=>k==='UPLOAD_FOLDER_ID'?'F1':null})},
 Drive:{Files:{list(o){lists++;assert.match(o.q,/^'F1' in parents and trashed=false and createdTime < '/);const cut=Date.parse(o.q.match(/createdTime < '([^']+)'/)[1]);const all=files.filter(f=>!f.trashed&&f.t<cut),start=Number(o.pageToken||0),page=all.slice(start,start+2);return{files:page.map(f=>({id:f.id})),nextPageToken:start+2<all.length?String(start+2):undefined};},update(p,id){files.find(f=>f.id===id).trashed=p.trashed;}}},
 ScriptApp:{getProjectTriggers:()=>triggers,newTrigger:h=>({timeBased:()=>({everyDays:()=>({atHour:()=>({create(){triggers.push({getHandlerFunction:()=>h,getUniqueId:()=>'T1'});}})})})})}};
vm.createContext(ctx);['Code.gs','Repairs.gs','DriveUpload.gs'].forEach(f=>vm.runInContext(fs.readFileSync(dir+'/'+f,'utf8'),ctx));
ctx.rows_=k=>k==='repairs'?[{filesJson:JSON.stringify([{id:'usedOld'}])},{filesJson:''},{filesJson:'not json'}]:[];
assert.strictEqual(vm.runInContext("installDailyTrigger_('cleanupOrphanUploads', 3)",ctx),true,'first install creates trigger');
assert.strictEqual(vm.runInContext("installDailyTrigger_('cleanupOrphanUploads', 3)",ctx),false,'second install is a no-op');
assert.strictEqual(triggers.length,1,'only one trigger exists');
assert.throws(()=>ctx.cleanupOrphanUploads(),/trigger/,'direct call without event refused');
assert.throws(()=>ctx.cleanupOrphanUploads({triggerUid:'guess'}),/trigger/,'forged trigger id refused');
assert.ok(files.every(f=>f.id==='alreadyTrashed'||!f.trashed),'refused calls trash nothing');
const n=ctx.cleanupOrphanUploads({triggerUid:'T1'});
const st=Object.fromEntries(files.map(f=>[f.id,!!f.trashed]));
assert.deepStrictEqual(st,{orphanOld:true,usedOld:false,orphanNew:false,alreadyTrashed:true,bulk0:true,bulk1:true,bulk2:true},'only old unreferenced files trashed, across pages');
assert.strictEqual(n,4,'reports trashed count');assert.ok(lists>=2,'followed nextPageToken');
assert.strictEqual(ctx.cleanupOrphanUploads({triggerUid:'T1'}),0,'second run trashes nothing');
console.log('CLEANUP_OK');

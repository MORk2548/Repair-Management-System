/** Drive resumable upload proxy. The browser sends bounded chunks through google.script.run. */
function startUpload(token,meta) {
  const user=requireUser_(token,['User']);meta=meta||{};
  const name=String(meta.name||'').replace(/[\\/:*?"<>|]/g,'_'), mime=String(meta.mimeType||'application/octet-stream'), size=Number(meta.size);
  if(!name||!Number.isFinite(size)||size<=0||size>100*1024*1024)throw new Error('ไฟล์ต้องมีขนาดไม่เกิน 100 MB');
  if(!/^image\/(jpeg|png|gif|webp|heic)$/.test(mime))throw new Error('รองรับไฟล์รูปภาพ JPG, PNG, GIF, WEBP หรือ HEIC เท่านั้น');
  const folderId=PropertiesService.getScriptProperties().getProperty('UPLOAD_FOLDER_ID');if(!folderId)throw new Error('ไม่พบโฟลเดอร์แนบไฟล์ กรุณารัน setup_()');
  const response=UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&fields=id,name,mimeType,webViewLink',{
    method:'post',contentType:'application/json',payload:JSON.stringify({name,parents:[folderId],mimeType:mime,description:'Repair attachment uploaded by '+user.username,appProperties:{repairUploaderId:String(user.userId)}}),
    headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken(),'X-Upload-Content-Type':mime,'X-Upload-Content-Length':String(size)},muteHttpExceptions:true
  });
  if(response.getResponseCode()!==200&&response.getResponseCode()!==201)throw new Error('เริ่มอัปโหลดไม่ได้: '+response.getContentText().slice(0,250));
  const location=response.getHeaders().Location;if(!location)throw new Error('Drive ไม่ส่ง URL สำหรับอัปโหลดกลับมา');
  const key=Utilities.getUuid();CacheService.getScriptCache().put('upload:'+key,JSON.stringify({url:location,userId:user.userId,size,mime,name}),21600);
  return {uploadId:key,chunkSize:1024*1024};
}
function uploadChunk(token,uploadId,index,totalChunks,base64Chunk) {
  const user=requireUser_(token,['User']),cache=CacheService.getScriptCache(),raw=cache.get('upload:'+uploadId);if(!raw)throw new Error('เซสชันอัปโหลดหมดอายุ กรุณาเลือกไฟล์ใหม่');
  const session=JSON.parse(raw);if(session.userId!==user.userId)throw new Error('เซสชันอัปโหลดไม่ถูกต้อง');
  const bytes=Utilities.base64Decode(base64Chunk), start=Number(index)*1024*1024, end=start+bytes.length-1;
  if(bytes.length===0||start>=session.size||end>=session.size)throw new Error('ข้อมูลไฟล์ไม่ถูกต้อง');
  const response=UrlFetchApp.fetch(session.url,{method:'put',contentType:session.mime,payload:bytes,
    headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken(),'Content-Range':'bytes '+start+'-'+end+'/'+session.size},muteHttpExceptions:true});
  const code=response.getResponseCode();
  if(code===308)return {done:false,received:end+1};
  if(code===200||code===201){cache.remove('upload:'+uploadId);const file=JSON.parse(response.getContentText());return {done:true,file:{id:file.id,name:file.name,mimeType:file.mimeType,url:file.webViewLink||'https://drive.google.com/open?id='+file.id}};}
  throw new Error('อัปโหลดไฟล์ไม่สำเร็จ (HTTP '+code+'): '+response.getContentText().slice(0,200));
}
/** Returns a data URL preview for one attachment of a repair the caller may view, or null when no preview exists. */
function getRepairImage(token,repairId,fileId) {
  const user=requireUser_(token), repair=rows_('repairs').find(r=>String(r.repairId)===String(repairId));
  if(!repair||(user.role==='User'&&String(repair.reporterId)!==String(user.userId)))throw new Error('ไม่พบรายการแจ้งซ่อม');
  if(!parseJson_(repair.filesJson,[]).some(f=>String(f.id)===String(fileId)))throw new Error('ไม่พบไฟล์แนบ');
  const file=Drive.Files.get(fileId,{fields:'mimeType,size,thumbnailLink'}), toDataUrl=blob=>'data:'+(blob.getContentType()||'image/jpeg')+';base64,'+Utilities.base64Encode(blob.getBytes());
  // Drive thumbnails are JPEG/PNG, so HEIC uploads also get a browser-viewable preview.
  if(file.thumbnailLink){const res=UrlFetchApp.fetch(file.thumbnailLink.replace(/=s\d+$/,'=s1200'),{headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()},muteHttpExceptions:true});if(res.getResponseCode()===200)return toDataUrl(res.getBlob());}
  if(file.mimeType!=='image/heic'&&Number(file.size)<=5*1024*1024)return toDataUrl(DriveApp.getFileById(fileId).getBlob());
  return null;
}
/** Daily trigger handler: trashes uploads older than a day that no repair references (abandoned forms, failed submits). */
function cleanupOrphanUploads(e) {
  // Public so the time trigger can call it; the trigger id check keeps google.script.run callers out.
  if(!e||!e.triggerUid||!ScriptApp.getProjectTriggers().some(t=>t.getUniqueId()===e.triggerUid))throw new Error('ใช้ได้เฉพาะจาก trigger ของระบบ');
  return trashOrphanUploads_(new Date(Date.now()-24*60*60*1000));
}
function trashOrphanUploads_(cutoff) {
  const folderId=PropertiesService.getScriptProperties().getProperty('UPLOAD_FOLDER_ID');if(!folderId)return 0;
  const referenced=new Set();rows_('repairs').forEach(r=>parseJson_(r.filesJson,[]).forEach(f=>referenced.add(String(f.id))));
  // Collect before trashing: trashing mid-listing changes the trashed=false result set and can skip files on later pages.
  const orphans=[];let pageToken;
  do{
    const page=Drive.Files.list({q:"'"+folderId+"' in parents and trashed=false and createdTime < '"+cutoff.toISOString()+"'",fields:'nextPageToken,files(id)',pageSize:1000,pageToken});
    (page.files||[]).forEach(f=>{if(!referenced.has(String(f.id)))orphans.push(f.id);});
    pageToken=page.nextPageToken;
  }while(pageToken);
  orphans.forEach(id=>Drive.Files.update({trashed:true},id));
  console.log('Trashed orphan uploads: '+orphans.length);
  return orphans.length;
}
function installUploadCleanupTrigger_() {
  if(ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='cleanupOrphanUploads'))return false;
  ScriptApp.newTrigger('cleanupOrphanUploads').timeBased().everyDays(1).atHour(3).create();return true;
}

// Builds .audit/preview.html: the app with a stubbed google.script.run (tests/ui/stub.html) and window.runAudit() (tests/ui/audit.js).
// Serve .audit with any static server, open preview.html (?role=User for the reporter view), resize, then run: await runAudit()
const path=require('path'),repo=path.join(__dirname,'..','..');
const fs=require('fs'),S=__dirname,stub='stub.html',src=repo,out=path.join(repo,'.audit','preview.html');fs.mkdirSync(path.dirname(out),{recursive:true});
let h=fs.readFileSync(src+'/Index.html','utf8').replace('<meta charset="utf-8">','<meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">');
h=h.replace("<?!= include('Styles'); ?>",()=>fs.readFileSync(src+'/Styles.html','utf8')).replace("<?!= include('Client'); ?>",()=>fs.readFileSync(S+'/'+stub,'utf8')+fs.readFileSync(src+'/Client.html','utf8')+'<script>'+fs.readFileSync(S+'/audit.js','utf8')+'</script>');
fs.writeFileSync(out,h);
